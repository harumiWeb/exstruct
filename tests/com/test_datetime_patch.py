"""Excel COM integration tests for typed temporal patch values."""

from __future__ import annotations

from datetime import datetime, time, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.utils.datetime import MAC_EPOCH
import pytest
import xlwings as xw

from exstruct.edit import PatchOp, PatchRequest, patch_workbook
import exstruct.edit.internal as internal_edit

pytestmark = pytest.mark.com


def _create_cell_workbook(
    path: Path, value: object, number_format: str, *, date1904: bool = False
) -> None:
    workbook = Workbook()
    if date1904:
        workbook.epoch = MAC_EPOCH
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


@pytest.mark.parametrize("date1904", [False, True])
@pytest.mark.parametrize("conditional_op", ["set_value_if", "set_formula_if"])
@pytest.mark.parametrize(
    ("current_value", "matches"),
    [(time(3, 4, 5), True), (datetime(2025, 1, 2, 3, 4, 5), False)],
)
def test_com_time_condition_uses_epoch_relative_day_serial(
    tmp_path: Path,
    date1904: bool,
    conditional_op: str,
    current_value: time | datetime,
    matches: bool,
) -> None:
    source = tmp_path / "time-condition-source.xlsx"
    output = tmp_path / "time-condition-output.xlsx"
    _create_cell_workbook(source, current_value, "hh:mm:ss", date1904=date1904)
    operation: dict[str, object] = {
        "op": conditional_op,
        "sheet": "Sheet1",
        "cell": "A1",
        "expected": "03:04:05",
        "expected_type": "date",
    }
    if conditional_op == "set_value_if":
        operation["value"] = "updated"
    else:
        operation["formula"] = "=1+1"

    result = patch_workbook(
        PatchRequest(
            xlsx_path=source,
            out_dir=tmp_path,
            out_name=output.name,
            ops=[PatchOp.model_validate(operation)],
            backend="com",
        )
    )

    assert result.error is None
    assert result.engine == "com"
    assert result.patch_diff[0].status == ("applied" if matches else "skipped")
    reopened = load_workbook(output, data_only=False)
    cell = reopened["Sheet1"]["A1"]
    if matches:
        assert cell.value == ("updated" if conditional_op == "set_value_if" else "=1+1")
    else:
        assert cell.value == current_value
    reopened.close()


@pytest.mark.parametrize("conditional_op", ["set_value_if", "set_formula_if"])
def test_com_fractional_time_condition_uses_value2_serial(
    tmp_path: Path, conditional_op: str
) -> None:
    source = tmp_path / "fractional-time-condition-source.xlsx"
    output = tmp_path / "fractional-time-condition-output.xlsx"
    actual = time(3, 4, 5, 123456)
    adjacent_neighbor = time(3, 4, 5, 123455)
    rounded_neighbor = time(3, 4, 5, 123000)
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Sheet1"
    for cell_ref in ("A1", "A2", "A3"):
        sheet[cell_ref] = actual
        sheet[cell_ref].number_format = "hh:mm:ss.000"
    workbook.save(source)
    workbook.close()

    operations: list[PatchOp] = []
    for cell_ref, expected in (
        ("A1", actual),
        ("A2", adjacent_neighbor),
        ("A3", rounded_neighbor),
    ):
        operation: dict[str, object] = {
            "op": conditional_op,
            "sheet": "Sheet1",
            "cell": cell_ref,
            "expected": expected.isoformat(timespec="microseconds"),
            "expected_type": "date",
        }
        if conditional_op == "set_value_if":
            operation["value"] = "updated"
        else:
            operation["formula"] = "=1+1"
        operations.append(PatchOp.model_validate(operation))

    result = patch_workbook(
        PatchRequest(
            xlsx_path=source,
            out_dir=tmp_path,
            out_name=output.name,
            ops=operations,
            backend="com",
        )
    )

    assert result.error is None
    assert result.engine == "com"
    assert [item.status for item in result.patch_diff] == [
        "applied",
        "skipped",
        "skipped",
    ]
    reopened = load_workbook(output, data_only=False)
    sheet = reopened["Sheet1"]
    assert sheet["A1"].value == (
        "updated" if conditional_op == "set_value_if" else "=1+1"
    )
    assert sheet["A2"].number_format == "hh:mm:ss.000"
    assert sheet["A3"].number_format == "hh:mm:ss.000"
    reopened.close()

    # Check the stored subsecond fraction directly, since openpyxl's public
    # time conversion rounds to the display-oriented millisecond precision.
    app = xw.App(visible=False, add_book=False)
    try:
        excel_book = app.books.open(str(output))
        try:
            for cell_ref in ("A2", "A3"):
                excel_cell = excel_book.sheets[0].range(cell_ref)
                assert excel_cell.number_format == "hh:mm:ss.000"
                assert excel_cell.api.Value2 == float(
                    f"{internal_edit._time_to_excel_serial(actual):.15g}"
                )
        finally:
            excel_book.close()
    finally:
        app.quit()


@pytest.mark.parametrize("conditional_op", ["set_value_if", "set_formula_if"])
def test_com_date_condition_matches_month_only_calendar_format(
    tmp_path: Path, conditional_op: str
) -> None:
    source = tmp_path / "month-condition-source.xlsx"
    output = tmp_path / "month-condition-output.xlsx"
    _create_cell_workbook(source, datetime(2025, 1, 2), "mmm")
    operation: dict[str, object] = {
        "op": conditional_op,
        "sheet": "Sheet1",
        "cell": "A1",
        "expected": "2025-01-02",
        "expected_type": "date",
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
            out_name=output.name,
            ops=[PatchOp.model_validate(operation)],
            backend="com",
        )
    )

    assert result.error is None
    assert result.engine == "com"
    assert result.patch_diff[0].status == "applied"
    reopened = load_workbook(output, data_only=False)
    cell = reopened["Sheet1"]["A1"]
    assert cell.value == expected_value
    assert cell.number_format == "mmm"
    reopened.close()


@pytest.mark.parametrize("conditional_op", ["set_value_if", "set_formula_if"])
@pytest.mark.parametrize(
    ("formula", "number_format", "expected", "expected_type"),
    [
        ("=DATE(2025,1,2)", "yyyy-mm-dd", "2025-01-02", "date"),
        ("=TIME(3,4,5)", "hh:mm:ss", "03:04:05", "date"),
        ("=7", "[h]:mm:ss", "P1W", "duration"),
    ],
)
def test_com_typed_conditions_do_not_replace_formula_with_result(
    tmp_path: Path,
    conditional_op: str,
    formula: str,
    number_format: str,
    expected: str,
    expected_type: str,
) -> None:
    source = tmp_path / "formula-condition-source.xlsx"
    output = tmp_path / "formula-condition-output.xlsx"
    _create_cell_workbook(source, formula, number_format)
    operation: dict[str, object] = {
        "op": conditional_op,
        "sheet": "Sheet1",
        "cell": "A1",
        "expected": expected,
        "expected_type": expected_type,
    }
    if conditional_op == "set_value_if":
        operation["value"] = "updated"
    else:
        operation["formula"] = "=2+2"

    result = patch_workbook(
        PatchRequest(
            xlsx_path=source,
            out_dir=tmp_path,
            out_name=output.name,
            ops=[PatchOp.model_validate(operation)],
            backend="com",
        )
    )

    assert result.error is None
    assert result.engine == "com"
    assert result.patch_diff[0].status == "skipped"
    reopened = load_workbook(output, data_only=False)
    cell = reopened["Sheet1"]["A1"]
    assert cell.value == formula
    assert (
        internal_edit._temporal_format_family(cell.number_format)
        == {
            "yyyy-mm-dd": "calendar",
            "hh:mm:ss": "clock",
            "[h]:mm:ss": "duration",
        }[number_format]
    )
    reopened.close()


@pytest.mark.parametrize("conditional_op", ["set_value_if", "set_formula_if"])
def test_com_auto_formula_text_condition_still_matches(
    tmp_path: Path, conditional_op: str
) -> None:
    source = tmp_path / "auto-formula-source.xlsx"
    output = tmp_path / "auto-formula-output.xlsx"
    _create_cell_workbook(source, "=7", "General")
    operation: dict[str, object] = {
        "op": conditional_op,
        "sheet": "Sheet1",
        "cell": "A1",
        "expected": "=7",
    }
    if conditional_op == "set_value_if":
        operation["value"] = "updated"
        expected_value = "updated"
    else:
        operation["formula"] = "=2+2"
        expected_value = "=2+2"

    result = patch_workbook(
        PatchRequest(
            xlsx_path=source,
            out_dir=tmp_path,
            out_name=output.name,
            ops=[PatchOp.model_validate(operation)],
            backend="com",
        )
    )

    assert result.error is None
    assert result.engine == "com"
    assert result.patch_diff[0].status == "applied"
    reopened = load_workbook(output, data_only=False)
    assert reopened["Sheet1"]["A1"].value == expected_value
    reopened.close()
