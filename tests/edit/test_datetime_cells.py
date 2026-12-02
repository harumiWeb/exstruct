"""Date-bearing cells must survive patch, inverse-op serialization, and undo."""

from __future__ import annotations

from datetime import date, datetime, time, timedelta
import json
from pathlib import Path
from types import SimpleNamespace

from openpyxl import Workbook, load_workbook
from openpyxl.utils.datetime import MAC_EPOCH
import pytest

from exstruct.edit import PatchOp, PatchRequest, patch_workbook
import exstruct.edit.internal as internal_edit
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


def test_inverse_json_round_trip_restores_general_format_for_numeric_value(
    tmp_path: Path,
) -> None:
    source = tmp_path / "source.xlsx"
    patched = tmp_path / "patched.xlsx"
    undone = tmp_path / "undone.xlsx"
    workbook = Workbook()
    workbook.active["A1"] = 42
    workbook.save(source)
    workbook.close()

    forward = patch_workbook(
        PatchRequest(
            xlsx_path=source,
            out_dir=tmp_path,
            out_name="patched.xlsx",
            ops=[
                PatchOp(
                    op="set_value",
                    sheet="Sheet",
                    cell="A1",
                    value="2025-01-02",
                    value_type="date",
                )
            ],
            backend="openpyxl",
            return_inverse_ops=True,
        )
    )
    assert forward.error is None
    assert forward.inverse_ops[0].number_format == "General"
    serialized = json.loads(
        json.dumps([op.model_dump(mode="json") for op in forward.inverse_ops])
    )
    reverse = patch_workbook(
        PatchRequest(
            xlsx_path=patched,
            out_dir=tmp_path,
            out_name="undone.xlsx",
            ops=[PatchOp.model_validate(item) for item in serialized],
            backend="openpyxl",
        )
    )
    assert reverse.error is None
    restored = load_workbook(undone)["Sheet"]["A1"]
    assert restored.value == 42
    assert restored.data_type == "n"
    assert restored.number_format == "General"


def test_inverse_json_round_trip_restores_formula_and_custom_format(
    tmp_path: Path,
) -> None:
    source = tmp_path / "source.xlsx"
    patched = tmp_path / "patched.xlsx"
    undone = tmp_path / "undone.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet["A1"] = "=1+1"
    sheet["A1"].number_format = "0.000"
    workbook.save(source)
    workbook.close()

    forward = patch_workbook(
        PatchRequest(
            xlsx_path=source,
            out_dir=tmp_path,
            out_name="patched.xlsx",
            ops=[PatchOp(op="set_value", sheet="Sheet", cell="A1", value=42)],
            backend="openpyxl",
            return_inverse_ops=True,
        )
    )
    assert forward.error is None
    assert forward.inverse_ops[0].op == "set_formula"
    assert forward.inverse_ops[0].number_format == "0.000"
    reverse = patch_workbook(
        PatchRequest(
            xlsx_path=patched,
            out_dir=tmp_path,
            out_name="undone.xlsx",
            ops=[
                PatchOp.model_validate(op.model_dump(mode="json"))
                for op in forward.inverse_ops
            ],
            backend="openpyxl",
        )
    )
    assert reverse.error is None
    restored = load_workbook(undone, data_only=False)["Sheet"]["A1"]
    assert restored.value == "=1+1"
    assert restored.number_format == "0.000"


@pytest.mark.parametrize(
    ("value", "original_format", "expected_format", "expected_value"),
    [
        (
            timedelta(days=7),
            "yyyy-mm-dd",
            "[h]:mm:ss",
            timedelta(days=7),
        ),
        (time(3, 4, 5), "[h]:mm:ss", "hh:mm:ss", time(3, 4, 5)),
        (
            date(2025, 1, 2),
            "[h]:mm:ss",
            "yyyy-mm-dd",
            datetime(2025, 1, 2),
        ),
        (
            timedelta(hours=3),
            "[h]:mm:ss.000",
            "[h]:mm:ss.000",
            timedelta(hours=3),
        ),
        (
            datetime(2025, 1, 2, 3, 4, 5),
            "dd mmm yyyy h:mm",
            "dd mmm yyyy h:mm",
            datetime(2025, 1, 2, 3, 4, 5),
        ),
    ],
)
def test_typed_temporal_write_changes_only_incompatible_format_family(
    tmp_path: Path,
    value: date | datetime | time | timedelta,
    original_format: str,
    expected_format: str,
    expected_value: datetime | time | timedelta,
) -> None:
    source = tmp_path / "source.xlsx"
    output = tmp_path / "output.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet["A1"] = "old"
    sheet["A1"].number_format = original_format
    workbook.save(source)
    workbook.close()

    result = patch_workbook(
        PatchRequest(
            xlsx_path=source,
            out_dir=tmp_path,
            out_name="output.xlsx",
            ops=[PatchOp(op="set_value", sheet="Sheet", cell="A1", value=value)],
            backend="openpyxl",
        )
    )
    assert result.error is None
    restored = load_workbook(output)["Sheet"]["A1"]
    assert restored.value == expected_value
    assert restored.number_format == expected_format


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
        (
            {
                "op": "set_value_if",
                "sheet": "Sheet1",
                "cell": "A1",
                "expected": "old",
                "value": "new",
                "number_format": "0.00",
            },
            "number_format",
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
    assert set_value is not None and "number_format" in set_value.optional
    set_formula = get_patch_op_schema("set_formula")
    assert set_formula is not None and "number_format" in set_formula.optional
    assert "number_format" not in set_value_if.optional
    model_schema = EnginePatchOp.model_json_schema()
    assert "expected_type" in model_schema["properties"]
    assert "value_type" in model_schema["properties"]
    assert "number_format" in model_schema["properties"]


@pytest.mark.parametrize("model", [InternalPatchOp, EnginePatchOp])
@pytest.mark.parametrize("op_name", ["set_value", "set_formula"])
def test_both_patch_models_accept_number_format_for_cell_restore(
    model: type[InternalPatchOp] | type[EnginePatchOp], op_name: str
) -> None:
    payload: dict[str, object] = {
        "op": op_name,
        "sheet": "Sheet1",
        "cell": "A1",
        "number_format": "General",
    }
    if op_name == "set_value":
        payload["value"] = 42
    else:
        payload["formula"] = "=1+1"
    operation = model.model_validate(payload)
    assert operation.number_format == "General"


class _FakeXlwingsRange:
    def __init__(
        self,
        value: object,
        number_format: str,
        value2: object,
        formula: str | None = None,
    ) -> None:
        self._value = value
        self.number_format = number_format
        self.api = SimpleNamespace(Value2=value2)
        self.raw_value = value2
        self.formula = formula

    @property
    def value(self) -> object:
        return self._value

    @value.setter
    def value(self, value: object) -> None:
        self._value = value
        self.api.Value2 = value
        self.raw_value = value


class _FakeXlwingsSheet:
    def __init__(self, cell: _FakeXlwingsRange) -> None:
        self.cell = cell

    def range(self, _cell: str) -> _FakeXlwingsRange:
        return self.cell


@pytest.mark.parametrize(
    ("value", "original_format", "expected_value", "expected_format"),
    [
        (time(3, 4, 5), "yyyy-mm-dd", 11_045 / 86_400, "hh:mm:ss"),
        (
            time(3, 4, 5, 500_000),
            "General",
            11_045.5 / 86_400,
            "hh:mm:ss",
        ),
        (
            timedelta(days=-1, hours=3),
            "hh:mm:ss",
            -75_600 / 86_400,
            "[h]:mm:ss",
        ),
        (
            timedelta(seconds=1, microseconds=500_000),
            "General",
            1.5 / 86_400,
            "[h]:mm:ss",
        ),
        (
            time(3, 4, 5),
            "hh:mm:ss.000",
            11_045 / 86_400,
            "hh:mm:ss.000",
        ),
        (date(2025, 1, 2), "dd mmm yyyy", date(2025, 1, 2), "dd mmm yyyy"),
        (
            datetime(2025, 1, 2, 3, 4, 5),
            "General",
            datetime(2025, 1, 2, 3, 4, 5),
            "yyyy-mm-dd hh:mm:ss",
        ),
        (42, "General", 42, "General"),
        ("text", "General", "text", "General"),
    ],
)
def test_xlwings_temporal_values_use_excel_serials_and_compatible_formats(
    value: object,
    original_format: str,
    expected_value: object,
    expected_format: str,
) -> None:
    cell = _FakeXlwingsRange(None, original_format, None)
    result = internal_edit._set_xlwings_cell_value(
        cell, value, False, op_name="set_value"
    )
    assert result.value == value
    if isinstance(expected_value, float):
        assert cell.value == pytest.approx(expected_value)
    else:
        assert cell.value == expected_value
    assert cell.number_format == expected_format


@pytest.mark.parametrize("conditional_op", ["set_value_if", "set_formula_if"])
@pytest.mark.parametrize("matches", [True, False])
def test_xlwings_conditional_ops_compare_elapsed_duration_serial(
    conditional_op: str, matches: bool
) -> None:
    cell = _FakeXlwingsRange(
        datetime(1900, 1, 7),
        "[h]:mm:ss",
        7 if matches else 6,
    )
    payload: dict[str, object] = {
        "op": conditional_op,
        "sheet": "Sheet1",
        "cell": "A1",
        "expected": "P1W",
        "expected_type": "duration",
    }
    if conditional_op == "set_value_if":
        payload["value"] = "updated"
    else:
        payload["formula"] = "=1+1"
    operation = InternalPatchOp.model_validate(payload)

    result = internal_edit._apply_xlwings_cell_op(
        _FakeXlwingsSheet(cell), operation, 0, False
    )

    assert result.status == ("applied" if matches else "skipped")
    if matches:
        if conditional_op == "set_value_if":
            assert cell.value == "updated"
        else:
            assert cell.formula == "=1+1"


def test_xlwings_conditional_time_expectation_matches_time_family() -> None:
    cell = _FakeXlwingsRange(
        datetime(1899, 12, 30, 3, 4, 5),
        "hh:mm:ss",
        float(f"{11_045 / 86_400:.15g}"),
    )
    operation = InternalPatchOp.model_validate(
        {
            "op": "set_value_if",
            "sheet": "Sheet1",
            "cell": "A1",
            "expected": "03:04:05",
            "expected_type": "date",
            "value": "updated",
        }
    )
    result = internal_edit._apply_xlwings_cell_op(
        _FakeXlwingsSheet(cell), operation, 0, False
    )
    assert result.status == "applied"
    assert cell.value == "updated"


@pytest.mark.parametrize("conditional_op", ["set_value_if", "set_formula_if"])
@pytest.mark.parametrize(
    ("expected", "expected_status"),
    [
        (time(3, 4, 5, 123456), "applied"),
        (time(3, 4, 5, 123455), "skipped"),
        (time(3, 4, 5, 123000), "skipped"),
    ],
)
def test_xlwings_fractional_time_condition_compares_value2_serial(
    conditional_op: str,
    expected: time,
    expected_status: str,
) -> None:
    actual = time(3, 4, 5, 123456)
    rounded_value = datetime(1899, 12, 30, 3, 4, 5, 123000)
    serial = float(f"{internal_edit._time_to_excel_serial(actual):.15g}")
    cell = _FakeXlwingsRange(rounded_value, "hh:mm:ss.000", serial)
    payload: dict[str, object] = {
        "op": conditional_op,
        "sheet": "Sheet1",
        "cell": "A1",
        "expected": expected.isoformat(timespec="microseconds"),
        "expected_type": "date",
    }
    if conditional_op == "set_value_if":
        payload["value"] = "updated"
    else:
        payload["formula"] = "=1+1"
    operation = InternalPatchOp.model_validate(payload)

    result = internal_edit._apply_xlwings_cell_op(
        _FakeXlwingsSheet(cell), operation, 0, False
    )

    assert result.status == expected_status
    if expected_status == "applied":
        if conditional_op == "set_value_if":
            assert cell.value == "updated"
        else:
            assert cell.formula == "=1+1"
    else:
        assert cell.value == rounded_value
        assert cell.formula is None


def test_xlwings_time_expectation_rejects_calendar_serial_even_if_value_is_time() -> (
    None
):
    cell = _FakeXlwingsRange(time(3, 4, 5), "hh:mm:ss", 45_659 + 11_045 / 86_400)
    assert not internal_edit._xlwings_values_equal_for_condition(
        cell, time(3, 4, 5), "date"
    )


def test_openpyxl_time_expectation_does_not_ignore_datetime_date_component() -> None:
    assert not internal_edit._values_equal_for_condition(
        datetime(2025, 1, 2, 3, 4, 5), time(3, 4, 5), "date"
    )


@pytest.mark.parametrize(
    ("number_format", "expected_status"),
    [("yyyy-mm-dd", "applied"), ("General", "skipped")],
)
def test_xlwings_conditional_date_requires_calendar_format_family(
    number_format: str, expected_status: str
) -> None:
    cell = _FakeXlwingsRange(datetime(2025, 1, 2), number_format, 45_659)
    operation = InternalPatchOp.model_validate(
        {
            "op": "set_formula_if",
            "sheet": "Sheet1",
            "cell": "A1",
            "expected": "2025-01-02",
            "expected_type": "date",
            "formula": "=1+1",
        }
    )
    result = internal_edit._apply_xlwings_cell_op(
        _FakeXlwingsSheet(cell), operation, 0, False
    )
    assert result.status == expected_status
    assert (cell.formula == "=1+1") == (expected_status == "applied")


def test_xlwings_auto_conditional_comparison_keeps_raw_value_semantics() -> None:
    cell = _FakeXlwingsRange(42, "General", 42)
    operation = InternalPatchOp(
        op="set_value_if",
        sheet="Sheet1",
        cell="A1",
        expected=42,
        value="updated",
    )
    result = internal_edit._apply_xlwings_cell_op(
        _FakeXlwingsSheet(cell), operation, 0, False
    )
    assert result.status == "applied"
    assert cell.value == "updated"


@pytest.mark.parametrize(
    ("number_format", "expected_family"),
    [
        ("m", "calendar"),
        ("mm", "calendar"),
        ("mmm", "calendar"),
        ("mmmm", "calendar"),
        ("hh:mm", "clock"),
        ("mm:ss", "clock"),
        ("[h]:mm:ss", "duration"),
    ],
)
def test_temporal_format_family_distinguishes_months_from_minutes(
    number_format: str, expected_family: str
) -> None:
    assert internal_edit._temporal_format_family(number_format) == expected_family


@pytest.mark.parametrize(
    ("value", "expected_format", "expected_reopened"),
    [
        ("2025-01-03", "mmm", datetime(2025, 1, 3)),
        ("03:04:05", "hh:mm:ss", time(3, 4, 5)),
    ],
)
def test_mmm_calendar_format_is_preserved_or_replaced_by_temporal_family(
    tmp_path: Path,
    value: str,
    expected_format: str,
    expected_reopened: object,
) -> None:
    source = tmp_path / "month-format-source.xlsx"
    output = tmp_path / "month-format-output.xlsx"
    _write_scalar_workbook(source, datetime(2025, 1, 2), "mmm")

    result = patch_workbook(
        PatchRequest(
            xlsx_path=source,
            out_dir=tmp_path,
            out_name=output.name,
            ops=[
                PatchOp(
                    op="set_value",
                    sheet="Sheet1",
                    cell="A1",
                    value=value,
                    value_type="date",
                )
            ],
            backend="openpyxl",
        )
    )

    assert result.error is None
    reopened = load_workbook(output, data_only=False)
    cell = reopened["Sheet1"]["A1"]
    assert cell.value == expected_reopened
    assert cell.number_format == expected_format
    reopened.close()


@pytest.mark.parametrize("date1904", [False, True])
@pytest.mark.parametrize("conditional_op", ["set_value_if", "set_formula_if"])
@pytest.mark.parametrize(
    ("current_value", "matches"),
    [(time(3, 4, 5), True), (datetime(2025, 1, 2, 3, 4, 5), False)],
)
def test_openpyxl_time_condition_respects_date_component_and_epoch(
    tmp_path: Path,
    date1904: bool,
    conditional_op: str,
    current_value: time | datetime,
    matches: bool,
) -> None:
    source = tmp_path / "time-condition-source.xlsx"
    output = tmp_path / "time-condition-output.xlsx"
    workbook = Workbook()
    if date1904:
        workbook.epoch = MAC_EPOCH
    sheet = workbook.active
    assert sheet is not None
    sheet.title = "Sheet1"
    sheet["A1"] = current_value
    sheet["A1"].number_format = "hh:mm:ss"
    workbook.save(source)
    workbook.close()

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
            backend="openpyxl",
        )
    )
    assert result.error is None
    assert result.patch_diff[0].status == ("applied" if matches else "skipped")
    reopened = load_workbook(output, data_only=False)
    cell = reopened["Sheet1"]["A1"]
    if matches:
        assert cell.value == ("updated" if conditional_op == "set_value_if" else "=1+1")
    else:
        assert cell.value == current_value
    assert cell.number_format == "hh:mm:ss"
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
def test_openpyxl_typed_conditions_do_not_match_formula_results(
    tmp_path: Path,
    conditional_op: str,
    formula: str,
    number_format: str,
    expected: str,
    expected_type: str,
) -> None:
    source = tmp_path / "formula-condition-source.xlsx"
    output = tmp_path / "formula-condition-output.xlsx"
    _write_scalar_workbook(source, formula, number_format)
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
            backend="openpyxl",
        )
    )
    assert result.error is None
    assert result.patch_diff[0].status == "skipped"
    reopened = load_workbook(output, data_only=False)
    cell = reopened["Sheet1"]["A1"]
    assert cell.value == formula
    assert cell.number_format == number_format
    reopened.close()


@pytest.mark.parametrize("conditional_op", ["set_value_if", "set_formula_if"])
def test_openpyxl_auto_formula_text_condition_still_matches(
    tmp_path: Path, conditional_op: str
) -> None:
    source = tmp_path / "auto-formula-source.xlsx"
    output = tmp_path / "auto-formula-output.xlsx"
    _write_scalar_workbook(source, "=7", "General")
    operation: dict[str, object] = {
        "op": conditional_op,
        "sheet": "Sheet1",
        "cell": "A1",
        "expected": "=7",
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
            backend="openpyxl",
        )
    )
    assert result.error is None
    assert result.patch_diff[0].status == "applied"
    reopened = load_workbook(output, data_only=False)
    assert reopened["Sheet1"]["A1"].value == (
        "updated" if conditional_op == "set_value_if" else "=2+2"
    )
    reopened.close()
