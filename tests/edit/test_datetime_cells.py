"""Date-bearing cells must survive patch, inverse-op serialization, and undo."""

from __future__ import annotations

from datetime import date, datetime, time, timedelta
import json
from pathlib import Path

from openpyxl import Workbook, load_workbook
import pytest

from exstruct.edit import PatchOp, PatchRequest, patch_workbook
from exstruct.edit.internal import PatchOp as InternalPatchOp
from exstruct.edit.models import PatchOp as EnginePatchOp
from exstruct.edit.op_schema import get_patch_op_schema
from exstruct.edit.types import coerce_patch_scalar


def _workbook_with_date(path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Sheet1"
    sheet["A1"] = datetime(2025, 1, 1)
    workbook.save(path)
    workbook.close()


def test_patching_a_date_cell_captures_the_date_as_before(tmp_path: Path) -> None:
    """A date in the target cell used to fail PatchValue validation outright."""
    source = tmp_path / "book.xlsx"
    _workbook_with_date(source)

    result = patch_workbook(
        PatchRequest(
            xlsx_path=source,
            ops=[PatchOp(op="set_value", sheet="Sheet1", cell="A1", value="replaced")],
            backend="openpyxl",
            dry_run=True,
            return_inverse_ops=True,
        )
    )

    assert result.error is None
    assert result.patch_diff[0].before is not None
    assert result.patch_diff[0].before.value == datetime(2025, 1, 1)


def test_inverse_op_restores_a_real_date_through_json(tmp_path: Path) -> None:
    """The undo script is written to JSON, so the date hint must survive the trip."""
    source = tmp_path / "book.xlsx"
    _workbook_with_date(source)

    forward = patch_workbook(
        PatchRequest(
            xlsx_path=source,
            out_dir=tmp_path,
            out_name="patched.xlsx",
            ops=[PatchOp(op="set_value", sheet="Sheet1", cell="A1", value="replaced")],
            backend="openpyxl",
            return_inverse_ops=True,
        )
    )
    assert forward.error is None

    # Round-trip the inverse ops the way the CLI does: dump to JSON, read back.
    serialized = json.loads(
        json.dumps([op.model_dump(mode="json") for op in forward.inverse_ops])
    )
    assert forward.out_path is not None
    reverse = patch_workbook(
        PatchRequest(
            xlsx_path=Path(forward.out_path),
            out_dir=tmp_path,
            out_name="undone.xlsx",
            ops=[PatchOp.model_validate(op) for op in serialized],
            backend="openpyxl",
        )
    )
    assert reverse.error is None

    assert reverse.out_path is not None
    cell = load_workbook(reverse.out_path)["Sheet1"]["A1"]
    assert cell.value == datetime(2025, 1, 1)
    assert cell.data_type == "d", "undo downgraded the date cell to text"


def test_value_type_date_writes_a_date_not_a_string(tmp_path: Path) -> None:
    source = tmp_path / "book.xlsx"
    _workbook_with_date(source)

    result = patch_workbook(
        PatchRequest(
            xlsx_path=source,
            out_dir=tmp_path,
            out_name="out.xlsx",
            ops=[
                PatchOp(
                    op="set_value",
                    sheet="Sheet1",
                    cell="A1",
                    value="2026-12-25T00:00:00",
                    value_type="date",
                )
            ],
            backend="openpyxl",
        )
    )

    assert result.error is None
    assert result.out_path is not None
    assert load_workbook(result.out_path)["Sheet1"]["A1"].value == datetime(
        2026, 12, 25
    )


def test_value_type_auto_leaves_an_iso_string_alone() -> None:
    assert coerce_patch_scalar("2025-01-01", "auto") == "2025-01-01"
    assert coerce_patch_scalar("P1W", "auto") == "P1W"


def test_value_type_date_rejects_non_iso_text() -> None:
    with pytest.raises(ValueError, match="not an ISO date/time"):
        coerce_patch_scalar("hello", "date")


@pytest.mark.parametrize(
    ("hint", "source", "expected"),
    [
        ("date", "2025-01-02", date(2025, 1, 2)),
        ("date", "2025-01-02T03:04:05", datetime(2025, 1, 2, 3, 4, 5)),
        ("date", "03:04:05", time(3, 4, 5)),
        ("duration", "P1DT2H3M4S", timedelta(days=1, hours=2, minutes=3, seconds=4)),
        ("duration", "P1W", timedelta(days=7)),
        ("duration", "-P1W", timedelta(days=-7)),
        ("duration", "P1.5W", timedelta(days=10, hours=12)),
    ],
)
def test_explicit_scalar_hints_parse_json_values(
    hint: str, source: str, expected: date | datetime | time | timedelta
) -> None:
    assert coerce_patch_scalar(source, hint) == expected


@pytest.mark.parametrize("source", ["P1WT", "P1WT2H", "P1W2D", "P1M", "P1Y", "7 days"])
def test_duration_hint_rejects_forms_outside_fixed_length_iso_subset(
    source: str,
) -> None:
    with pytest.raises(ValueError, match="not an ISO 8601 duration"):
        coerce_patch_scalar(source, "duration")


def test_duration_week_hint_writes_seven_days(tmp_path: Path) -> None:
    source = tmp_path / "source.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Sheet1"
    sheet["A1"].number_format = "[h]:mm:ss"
    workbook.save(source)
    workbook.close()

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
                    value="P1W",
                    value_type="duration",
                )
            ],
            backend="openpyxl",
        )
    )

    assert result.error is None
    assert result.out_path is not None
    cell = load_workbook(result.out_path)["Sheet1"]["A1"]
    assert cell.value == timedelta(days=7)
    assert cell.number_format == "[h]:mm:ss"


@pytest.mark.parametrize("conditional_op", ["set_value_if", "set_formula_if"])
def test_conditional_duration_week_expectation_matches_seven_days(
    tmp_path: Path, conditional_op: str
) -> None:
    source = tmp_path / "source.xlsx"
    _write_scalar_workbook(source, timedelta(days=7), "[h]:mm:ss")
    operation = {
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
            backend="openpyxl",
        )
    )

    assert result.error is None
    assert result.patch_diff[0].status == "applied"
    assert result.out_path is not None
    cell = load_workbook(result.out_path, data_only=False)["Sheet1"]["A1"]
    assert cell.value == expected_value
    assert cell.number_format == "[h]:mm:ss"


def _write_scalar_workbook(path: Path, value: object, number_format: str) -> None:
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Sheet1"
    sheet["A1"] = value
    sheet["A1"].number_format = number_format
    workbook.save(path)
    workbook.close()


@pytest.mark.parametrize(
    ("value", "number_format", "expected"),
    [
        (date(2025, 1, 2), "yyyy-mm-dd", datetime(2025, 1, 2)),
        (
            datetime(2025, 1, 2, 3, 4, 5),
            "yyyy-mm-dd hh:mm:ss",
            datetime(2025, 1, 2, 3, 4, 5),
        ),
        (time(3, 4, 5), "hh:mm:ss", time(3, 4, 5)),
        (timedelta(days=1, hours=2), "[h]:mm:ss", timedelta(days=1, hours=2)),
    ],
)
def test_python_temporal_scalars_can_be_written_as_cell_values(
    tmp_path: Path,
    value: date | datetime | time | timedelta,
    number_format: str,
    expected: datetime | time | timedelta,
) -> None:
    source = tmp_path / "source.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Sheet1"
    sheet["A1"].number_format = number_format
    workbook.save(source)
    workbook.close()

    result = patch_workbook(
        PatchRequest(
            xlsx_path=source,
            out_dir=tmp_path,
            out_name="output.xlsx",
            ops=[PatchOp(op="set_value", sheet="Sheet1", cell="A1", value=value)],
            backend="openpyxl",
        )
    )
    assert result.error is None
    assert result.out_path is not None
    cell = load_workbook(result.out_path)["Sheet1"]["A1"]
    assert cell.value == expected
    assert cell.data_type == "d"
    assert cell.number_format == number_format


@pytest.mark.parametrize(
    ("value", "number_format", "serialized", "expected_restored"),
    [
        (
            datetime(2025, 1, 2, 3, 4, 5),
            "yyyy-mm-dd hh:mm:ss",
            "2025-01-02T03:04:05",
            datetime(2025, 1, 2, 3, 4, 5),
        ),
        (time(3, 4, 5), "hh:mm:ss", "03:04:05", time(3, 4, 5)),
        (
            timedelta(days=1, hours=2, minutes=3),
            "[h]:mm:ss",
            "P1DT2H3M",
            timedelta(days=1, hours=2, minutes=3),
        ),
    ],
)
def test_inverse_json_round_trip_restores_datetime_time_and_duration(
    tmp_path: Path,
    value: object,
    number_format: str,
    serialized: str,
    expected_restored: datetime | time | timedelta,
) -> None:
    source = tmp_path / "source.xlsx"
    patched = tmp_path / "patched.xlsx"
    undone = tmp_path / "undone.xlsx"
    _write_scalar_workbook(source, value, number_format)

    forward = patch_workbook(
        PatchRequest(
            xlsx_path=source,
            out_dir=tmp_path,
            out_name="patched.xlsx",
            ops=[PatchOp(op="set_value", sheet="Sheet1", cell="A1", value="changed")],
            backend="openpyxl",
            return_inverse_ops=True,
        )
    )
    assert forward.error is None
    assert forward.inverse_ops[0].value_type == (
        "duration" if isinstance(value, timedelta) else "date"
    )
    json_ops = json.loads(
        json.dumps([op.model_dump(mode="json") for op in forward.inverse_ops])
    )
    assert json_ops[0]["value"] == serialized
    reverse = patch_workbook(
        PatchRequest(
            xlsx_path=patched,
            out_dir=tmp_path,
            out_name="undone.xlsx",
            ops=[PatchOp.model_validate(item) for item in json_ops],
            backend="openpyxl",
        )
    )
    assert reverse.error is None
    restored = load_workbook(undone)["Sheet1"]["A1"]
    assert restored.value == expected_restored
    assert restored.data_type == "d"
    assert restored.number_format == number_format


@pytest.mark.parametrize(
    ("value", "number_format", "expected_json", "expected_type"),
    [
        (datetime(2025, 1, 2), "yyyy-mm-dd", "2025-01-02", "date"),
        (
            datetime(2025, 1, 2, 3, 4, 5),
            "yyyy-mm-dd hh:mm:ss",
            "2025-01-02T03:04:05",
            "date",
        ),
        (time(3, 4, 5), "hh:mm:ss", "03:04:05", "date"),
        (timedelta(days=1, hours=2), "[h]:mm:ss", "P1DT2H", "duration"),
    ],
)
@pytest.mark.parametrize("conditional_op", ["set_value_if", "set_formula_if"])
@pytest.mark.parametrize("matches", [True, False])
def test_conditional_ops_parse_date_time_and_duration_expectations(
    tmp_path: Path,
    value: object,
    number_format: str,
    expected_json: str,
    expected_type: str,
    conditional_op: str,
    matches: bool,
) -> None:
    source = tmp_path / "source.xlsx"
    output = tmp_path / "output.xlsx"
    _write_scalar_workbook(source, value, number_format)
    expected = (
        expected_json
        if matches
        else ("P2D" if expected_type == "duration" else "1999-12-31")
    )
    operation = {
        "op": conditional_op,
        "sheet": "Sheet1",
        "cell": "A1",
        "expected": expected,
        "expected_type": expected_type,
    }
    if conditional_op == "set_value_if":
        operation["value"] = "updated"
    else:
        operation["formula"] = "=1+1"

    result = patch_workbook(
        PatchRequest(
            xlsx_path=source,
            out_dir=tmp_path,
            out_name="output.xlsx",
            ops=[PatchOp.model_validate(operation)],
            backend="openpyxl",
        )
    )
    assert result.error is None
    assert result.patch_diff[0].status == ("applied" if matches else "skipped")
    final_cell = load_workbook(output, data_only=False)["Sheet1"]["A1"]
    if matches:
        assert final_cell.value == (
            "updated" if conditional_op == "set_value_if" else "=1+1"
        )
    else:
        assert final_cell.value == value
    assert final_cell.number_format == number_format


def test_conditional_null_expected_still_matches_empty_cell(tmp_path: Path) -> None:
    source = tmp_path / "source.xlsx"
    workbook = Workbook()
    workbook.save(source)
    workbook.close()
    result = patch_workbook(
        PatchRequest(
            xlsx_path=source,
            out_dir=tmp_path,
            out_name="output.xlsx",
            ops=[
                PatchOp(
                    op="set_value_if",
                    sheet="Sheet",
                    cell="A1",
                    expected=None,
                    expected_type="date",
                    value="filled",
                )
            ],
            backend="openpyxl",
        )
    )
    assert result.error is None
    assert result.patch_diff[0].status == "applied"
    assert result.out_path is not None
    assert load_workbook(result.out_path)["Sheet"]["A1"].value == "filled"


@pytest.mark.parametrize("model", [InternalPatchOp, EnginePatchOp])
@pytest.mark.parametrize(
    ("payload", "field"),
    [
        (
            {
                "op": "set_formula",
                "sheet": "Sheet1",
                "cell": "A1",
                "formula": "=1",
                "value_type": "date",
            },
            "value_type",
        ),
        (
            {
                "op": "set_value",
                "sheet": "Sheet1",
                "cell": "A1",
                "value": 1,
                "expected_type": "date",
            },
            "expected_type",
        ),
        (
            {
                "op": "set_bold",
                "sheet": "Sheet1",
                "cell": "A1",
                "bold": True,
                "value_type": "duration",
            },
            "value_type",
        ),
    ],
)
def test_both_patch_models_reject_hints_on_unsupported_operations(
    model: type[InternalPatchOp] | type[EnginePatchOp],
    payload: dict[str, object],
    field: str,
) -> None:
    with pytest.raises(ValueError, match=field):
        model.model_validate(payload)


@pytest.mark.parametrize("model", [InternalPatchOp, EnginePatchOp])
@pytest.mark.parametrize(
    ("payload", "field"),
    [
        (
            {
                "op": "set_value",
                "sheet": "Sheet1",
                "cell": "A1",
                "value": "P1W",
                "value_type": "duration",
            },
            "value",
        ),
        (
            {
                "op": "set_value_if",
                "sheet": "Sheet1",
                "cell": "A1",
                "expected": "P1W",
                "expected_type": "duration",
                "value": "P1W",
                "value_type": "duration",
            },
            "value",
        ),
        (
            {
                "op": "set_value_if",
                "sheet": "Sheet1",
                "cell": "A1",
                "expected": "P1W",
                "expected_type": "duration",
                "value": "updated",
            },
            "expected",
        ),
        (
            {
                "op": "set_formula_if",
                "sheet": "Sheet1",
                "cell": "A1",
                "expected": "P1W",
                "expected_type": "duration",
                "formula": "=1+1",
            },
            "expected",
        ),
    ],
)
def test_both_patch_models_coerce_duration_weeks(
    model: type[InternalPatchOp] | type[EnginePatchOp],
    payload: dict[str, object],
    field: str,
) -> None:
    operation = model.model_validate(payload)
    assert getattr(operation, field) == timedelta(days=7)


def test_conditional_hint_schema_matches_supported_operations() -> None:
    set_value = get_patch_op_schema("set_value")
    set_value_if = get_patch_op_schema("set_value_if")
    set_formula_if = get_patch_op_schema("set_formula_if")
    assert set_value is not None and "value_type" in set_value.optional
    assert set_value_if is not None
    assert {"expected_type", "value_type"}.issubset(set_value_if.optional)
    assert set_formula_if is not None and "expected_type" in set_formula_if.optional
    model_schema = EnginePatchOp.model_json_schema()
    assert "expected_type" in model_schema["properties"]
    assert "value_type" in model_schema["properties"]
