import json
from pathlib import Path

from exstruct.io import save_auto_page_break_views, save_print_area_views
from exstruct.models import (
    Arrow,
    CellMetadata,
    CellRow,
    Chart,
    PrintArea,
    Shape,
    SheetData,
    SmartArt,
    SmartArtNode,
    WorkbookData,
)


def _workbook_with_print_area() -> WorkbookData:
    """
    Create a sample WorkbookData containing a single sheet configured for print-area tests.

    The returned WorkbookData has book_name "book.xlsx" and a single sheet "Sheet1" whose SheetData contains:
    - three rows with cells and one cell-level hyperlink,
    - four shapes (two rectangle shapes, one SmartArt, one Arrow) positioned to allow in/out-of-area filtering,
    - two charts (one inside the print area, one outside),
    - table_candidates ["A1:B2", "C1:C1"],
    - a single PrintArea spanning rows 1–2 and columns 0–1.

    Returns:
        WorkbookData: The constructed workbook suitable for tests of print-area view extraction.
    """
    shape_inside = Shape(id=1, text="inside", l=10, t=5, w=20, h=10, type="Rect")
    shape_outside = Shape(id=2, text="outside", l=200, t=200, w=30, h=30, type="Rect")
    smartart_inside = SmartArt(
        id=3,
        text="sa",
        l=15,
        t=8,
        w=20,
        h=10,
        layout="Layout",
        nodes=[SmartArtNode(text="root", kids=[])],
    )
    arrow_inside = Arrow(id=None, text="", l=5, t=5, w=20, h=2)
    chart_inside = Chart(
        name="c1",
        chart_type="Line",
        title=None,
        y_axis_title="",
        y_axis_range=[],
        w=50,
        h=30,
        series=[],
        l=0,
        t=0,
        error=None,
    )
    chart_outside = Chart(
        name="c2",
        chart_type="Line",
        title=None,
        y_axis_title="",
        y_axis_range=[],
        w=None,
        h=None,
        series=[],
        l=300,
        t=300,
        error=None,
    )
    sheet = SheetData(
        rows=[
            CellRow(r=1, c={"0": "A", "2": "skip"}, links={"2": "http://example.com"}),
            CellRow(r=2, c={"1": "B"}),
            CellRow(r=3, c={"1": "C"}),
        ],
        shapes=[shape_inside, smartart_inside, arrow_inside, shape_outside],
        charts=[chart_inside, chart_outside],
        table_candidates=["A1:B2", "C1:C1"],
        print_areas=[PrintArea(r1=1, c1=0, r2=2, c2=1)],
    )
    return WorkbookData(book_name="book.xlsx", sheets={"Sheet1": sheet})


def test_save_print_area_views_filters_rows_and_tables(tmp_path: Path) -> None:
    wb = _workbook_with_print_area()
    written = save_print_area_views(wb, tmp_path, fmt="json", pretty=True)
    assert len(written) == 1
    path = next(iter(written.values()))
    data = json.loads(path.read_text(encoding="utf-8"))
    assert data["sheet_name"] == "Sheet1"
    assert data["area"] == {"r1": 1, "c1": 0, "r2": 2, "c2": 1}
    # Only cells within the area remain; out-of-range cells and links are dropped.
    assert data["rows"] == [{"r": 1, "c": {"0": "A"}}, {"r": 2, "c": {"1": "B"}}]
    # Only table candidates fully contained in the print area remain.
    assert data["table_candidates"] == ["A1:B2"]
    # Shapes/Charts filtered by overlap; outside or size-less charts are dropped.
    kinds = {shape["kind"] for shape in data["shapes"]}
    assert kinds == {"shape", "smartart", "arrow"}
    assert len(data["charts"]) == 1 and data["charts"][0]["name"] == "c1"


def test_save_print_area_views_normalizes_when_requested(tmp_path: Path) -> None:
    wb = _workbook_with_print_area()
    # Shift the print area to demonstrate normalization.
    wb.sheets["Sheet1"].print_areas[0] = PrintArea(r1=2, c1=1, r2=3, c2=2)
    written = save_print_area_views(
        wb, tmp_path, fmt="json", pretty=False, normalize=True
    )
    path = next(iter(written.values()))
    data = json.loads(path.read_text(encoding="utf-8"))
    # Rows inside the area are re-based to start at 0, columns start at 0.
    assert data["rows"] == [{"r": 0, "c": {"0": "B"}}, {"r": 1, "c": {"0": "C"}}]
    # Shapes/charts may be dropped when they don't overlap; ensure no unexpected entries.
    assert "shapes" not in data or len(data["shapes"]) <= 1


def test_save_print_area_views_no_print_areas_returns_empty(tmp_path: Path) -> None:
    wb = _workbook_with_print_area()
    wb.sheets["Sheet1"].print_areas = []
    written = save_print_area_views(wb, tmp_path, fmt="json")
    assert written == {}


def test_print_area_filter_keeps_only_in_range_cell_metadata(tmp_path: Path) -> None:
    wb = _workbook_with_print_area()
    wb.sheets["Sheet1"].rows = [
        CellRow(
            r=1,
            c={"0": "00123", "2": "outside"},
            cell_metadata={
                "0": CellMetadata(kind="text"),
                "2": CellMetadata(kind="text"),
                "3": CellMetadata(kind="error", error="#N/A"),
            },
        ),
        CellRow(
            r=2,
            cell_metadata={
                "0": CellMetadata(kind="formula", cache_status="missing"),
                "3": CellMetadata(kind="formula", cache_status="missing"),
            },
        ),
    ]

    written = save_print_area_views(wb, tmp_path, fmt="json", normalize=True)
    payload = json.loads(next(iter(written.values())).read_text(encoding="utf-8"))

    assert payload["rows"] == [
        {
            "r": 0,
            "c": {"0": "00123"},
            "cell_metadata": {"0": {"kind": "text"}},
        },
        {
            "r": 1,
            "cell_metadata": {"0": {"kind": "formula", "cache_status": "missing"}},
        },
    ]


def test_area_exports_preserve_alpha_cells_links_and_metadata(tmp_path: Path) -> None:
    area = PrintArea(r1=1, c1=26, r2=2, c2=27)
    sheet = SheetData(
        rows=[
            CellRow(
                r=1,
                c={"Z": "left", "aa": "first", "AB": "second", "AC": "right"},
                links={"aa": "https://inside.example", "AC": "https://outside.example"},
                cell_metadata={
                    "Z": CellMetadata(kind="text"),
                    "aa": CellMetadata(kind="error", error="#N/A"),
                    "AB": CellMetadata(kind="number"),
                    "AC": CellMetadata(kind="text"),
                },
            ),
            CellRow(
                r=2,
                cell_metadata={
                    "AB": CellMetadata(kind="formula", cache_status="missing"),
                    "AC": CellMetadata(kind="text"),
                },
            ),
            CellRow(r=3, c={"AA": "outside row"}),
        ],
        print_areas=[area],
        auto_print_areas=[area],
    )
    workbook = WorkbookData(book_name="alpha.xlsx", sheets={"Alpha": sheet})

    for export_name, export in (
        ("print", save_print_area_views),
        ("auto", save_auto_page_break_views),
    ):
        preserve_dir = tmp_path / f"{export_name}-preserve"
        preserve_written = export(workbook, preserve_dir, fmt="json")
        preserve = json.loads(
            next(iter(preserve_written.values())).read_text(encoding="utf-8")
        )
        assert preserve["rows"] == [
            {
                "r": 1,
                "c": {"aa": "first", "AB": "second"},
                "links": {"aa": "https://inside.example"},
                "cell_metadata": {
                    "aa": {"kind": "error", "error": "#N/A"},
                    "AB": {"kind": "number"},
                },
            },
            {
                "r": 2,
                "cell_metadata": {"AB": {"kind": "formula", "cache_status": "missing"}},
            },
        ]

        normalize_dir = tmp_path / f"{export_name}-normalize"
        normalize_written = export(workbook, normalize_dir, fmt="json", normalize=True)
        normalized = json.loads(
            next(iter(normalize_written.values())).read_text(encoding="utf-8")
        )
        assert normalized["rows"] == [
            {
                "r": 0,
                "c": {"A": "first", "B": "second"},
                "links": {"A": "https://inside.example"},
                "cell_metadata": {
                    "A": {"kind": "error", "error": "#N/A"},
                    "B": {"kind": "number"},
                },
            },
            {
                "r": 1,
                "cell_metadata": {"B": {"kind": "formula", "cache_status": "missing"}},
            },
        ]
