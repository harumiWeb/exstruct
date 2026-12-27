from pydantic import ValidationError
import pytest

from exstruct.models import (
    Arrow,
    CellMetadata,
    CellRow,
    Chart,
    ChartSeries,
    Shape,
    SheetData,
    SmartArt,
    SmartArtNode,
    WorkbookData,
)


def test_モデルのデフォルトとオプション値() -> None:
    shape = Shape(id=1, text="t", l=1, t=2, w=None, h=None)
    assert shape.rotation is None
    assert shape.kind == "shape"

    arrow = Arrow(id=None, text="a", l=1, t=1, w=10, h=1)
    assert arrow.begin_arrow_style is None
    assert arrow.end_arrow_style is None
    assert arrow.kind == "arrow"

    smartart = SmartArt(
        id=3,
        text="sa",
        l=5,
        t=6,
        w=50,
        h=40,
        layout="Layout",
        nodes=[SmartArtNode(text="root", kids=[])],
    )
    assert smartart.layout == "Layout"
    assert smartart.nodes[0].text == "root"

    cell = CellRow(r=1, c={"0": "v"})
    assert cell.c["0"] == "v"

    chart_series = ChartSeries(name="s")
    assert chart_series.name_range is None
    assert chart_series.x_range is None
    assert chart_series.y_range is None

    chart = Chart(
        name="c",
        chart_type="Line",
        title=None,
        y_axis_title="",
        y_axis_range=[],
        series=[],
        l=0,
        t=0,
    )
    assert chart.error is None

    sheet = SheetData()
    assert sheet.rows == []
    assert sheet.shapes == []
    assert sheet.charts == []
    assert sheet.table_candidates == []

    wb = WorkbookData(book_name="b.xlsx", sheets={"S": sheet})
    assert wb.sheets["S"].rows == []


def test_directionのリテラル検証() -> None:
    with pytest.raises(ValidationError):
        Arrow(id=1, text="bad", l=0, t=0, w=None, h=None, direction="X")


def test_cellrowの数値正規化() -> None:
    cell = CellRow(r=1, c={"0": 123, "1": 1.5, "2": "text"})
    assert isinstance(cell.c["0"], int)
    assert isinstance(cell.c["1"], float)
    assert cell.c["2"] == "text"


def test_cellrow_keeps_typed_values_and_metadata() -> None:
    row = CellRow(
        r=2,
        c={"0": "00123", "1": 0, "2": False, "3": ""},
        cell_metadata={
            "0": CellMetadata(kind="text"),
            "3": CellMetadata(kind="text"),
            "4": CellMetadata(kind="error", error="#N/A"),
        },
    )

    assert row.c == {"0": "00123", "1": 0, "2": False, "3": ""}
    assert isinstance(row.c["0"], str)
    assert isinstance(row.c["1"], int)
    assert isinstance(row.c["2"], bool)
    assert row.cell_metadata is not None
    assert row.cell_metadata["4"].error == "#N/A"


def test_cellrow_allows_metadata_only_rows() -> None:
    row = CellRow(
        r=4,
        cell_metadata={"2": CellMetadata(kind="formula", cache_status="missing")},
    )

    assert row.c == {}
    assert row.cell_metadata is not None
    assert row.cell_metadata["2"].cache_status == "missing"


def test_cellrow_default_dump_omits_absent_typed_metadata() -> None:
    row = CellRow(r=1, c={"0": "legacy"})

    assert row.model_dump(mode="json") == {"r": 1, "c": {"0": "legacy"}, "links": None}


def test_arrow_only_fields_are_not_on_shape() -> None:
    """
    Ensure Arrow-specific identifier fields exist on Arrow instances and are absent from Shape instances.

    Verifies that an Arrow created with `begin_id` and `end_id` preserves those integer identifiers, and that a Shape does not expose `begin_id` or `end_id` attributes.
    """
    arrow = Arrow(
        id=None,
        text="a",
        l=1,
        t=1,
        w=10,
        h=2,
        begin_id=1,
        end_id=2,
    )
    shape = Shape(id=1, text="s", l=0, t=0, w=None, h=None)
    assert arrow.begin_id == 1
    assert arrow.end_id == 2
    assert not hasattr(shape, "begin_id")
    assert not hasattr(shape, "end_id")


def test_confidence_is_clamped_to_unit_interval() -> None:
    """Verify that backend confidence must stay within [0.0, 1.0]."""

    with pytest.raises(ValidationError):
        Shape(id=1, text="bad", l=0, t=0, w=None, h=None, confidence=-0.1)
    with pytest.raises(ValidationError):
        Chart(
            name="c",
            chart_type="Line",
            title=None,
            y_axis_title="",
            y_axis_range=[],
            series=[],
            l=0,
            t=0,
            confidence=1.1,
        )
