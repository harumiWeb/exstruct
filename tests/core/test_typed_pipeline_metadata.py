"""Typed metadata must survive the same coordinate filters as cell values."""

from exstruct.core.cell_types import MergedCellRange
from exstruct.core.pipeline import _filter_rows_excluding_merged_values
from exstruct.models import CellMetadata, CellRow


def test_merged_filter_keeps_unmerged_metadata_only_cells() -> None:
    rows = [
        CellRow(
            r=2,
            c={"0": "merged"},
            links={"0": "https://example.com/merged", "4": "https://example.com/error"},
            cell_metadata={
                "0": CellMetadata(kind="text"),
                "4": CellMetadata(kind="error", error="#N/A"),
            },
        )
    ]
    merged = [MergedCellRange(r1=2, c1=0, r2=2, c2=1, v="merged")]
    result = _filter_rows_excluding_merged_values(rows, merged)
    assert len(result) == 1
    assert result[0].c == {}
    assert result[0].cell_metadata == {"4": CellMetadata(kind="error", error="#N/A")}
    assert result[0].links == {"4": "https://example.com/error"}
    assert rows[0].c == {"0": "merged"}


def test_merged_filter_removes_metadata_with_its_coordinate() -> None:
    row = CellRow(
        r=2, c={}, cell_metadata={"0": CellMetadata(kind="error", error="#REF!")}
    )
    merged = [MergedCellRange(r1=2, c1=0, r2=3, c2=1, v=" ")]
    assert _filter_rows_excluding_merged_values([row], merged) == []
