from __future__ import annotations

from pathlib import Path
from types import SimpleNamespace

from openpyxl import Workbook
import pytest
import xlrd

from exstruct.core import cells
from exstruct.core.ooxml_session import OoxmlExtractionSession


def test_typed_ooxml_sorts_metadata_rows_before_hyperlink_lookup(
    tmp_path: Path,
) -> None:
    path = tmp_path / "typed-metadata-links.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Typed"
    worksheet["A1"] = "#N/A"
    worksheet["A1"].data_type = "e"
    worksheet["A1"].number_format = "00000"
    worksheet["A1"].hyperlink = "https://example.test/error"
    worksheet["A2"] = 42
    worksheet["A3"] = "=1+1"
    worksheet["A3"].hyperlink = "https://example.test/formula"
    workbook.save(path)

    with OoxmlExtractionSession(path) as session:
        without_formats = session.extract_cells(
            cell_value_mode="typed", include_links=True
        )["Typed"]
        with_formats = session.extract_cells(
            cell_value_mode="typed",
            include_cell_formats=True,
            include_links=True,
        )["Typed"]

    assert [row.r for row in without_formats] == [1, 2, 3]
    assert [row.r for row in with_formats] == [1, 2, 3]
    error_row, numeric_row, formula_row = with_formats
    assert error_row.c == {}
    assert error_row.links == {"0": "https://example.test/error"}
    assert error_row.cell_metadata is not None
    assert error_row.cell_metadata["0"].kind == "error"
    assert error_row.cell_metadata["0"].error == "#N/A"
    assert error_row.cell_metadata["0"].number_format == "00000"
    assert numeric_row.c == {"0": 42}
    assert formula_row.c == {}
    assert formula_row.links == {"0": "https://example.test/formula"}
    assert formula_row.cell_metadata is not None
    assert formula_row.cell_metadata["0"].kind == "formula"
    assert formula_row.cell_metadata["0"].cache_status == "missing"
    assert formula_row.cell_metadata["0"].number_format is None
    assert without_formats[0].cell_metadata is not None
    assert without_formats[0].cell_metadata["0"].kind == "error"
    assert without_formats[0].cell_metadata["0"].number_format is None


@pytest.mark.parametrize(
    ("include_cell_formats", "expected_number_format"),
    [(False, None), (True, "00000")],
)
def test_openpyxl_worksheet_error_metadata_obeys_format_option(
    include_cell_formats: bool, expected_number_format: str | None
) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet["A1"] = "#DIV/0!"
    worksheet["A1"].data_type = "e"
    worksheet["A1"].number_format = "00000"

    rows = cells.extract_sheet_cells_openpyxl_ws(
        worksheet,
        include_links=False,
        cell_value_mode="typed",
        include_cell_formats=include_cell_formats,
    )

    assert [row.r for row in rows] == [1]
    assert rows[0].c == {}
    assert rows[0].cell_metadata is not None
    error_metadata = rows[0].cell_metadata["0"]
    assert error_metadata.kind == "error"
    assert error_metadata.error == "#DIV/0!"
    assert error_metadata.number_format == expected_number_format


@pytest.mark.parametrize(
    ("include_cell_formats", "expected_number_format"),
    [(False, None), (True, "00000")],
)
def test_xlrd_error_metadata_obeys_format_option(
    monkeypatch: pytest.MonkeyPatch,
    include_cell_formats: bool,
    expected_number_format: str | None,
) -> None:
    error_code = next(iter(xlrd.error_text_from_code))
    source_cell = SimpleNamespace(
        ctype=xlrd.XL_CELL_ERROR, value=error_code, xf_index=0
    )
    sheet = SimpleNamespace(nrows=1, name="BIFF", row=lambda _index: [source_cell])
    book = SimpleNamespace(
        datemode=0,
        xf_list=[SimpleNamespace(format_key=165)],
        format_map={165: SimpleNamespace(format_str="00000")},
        sheets=lambda: [sheet],
        release_resources=lambda: None,
    )
    monkeypatch.setattr(
        xlrd,
        "open_workbook",
        lambda _path, *, on_demand, formatting_info: book,
    )

    row = cells.extract_sheet_cells(
        Path("synthetic.xls"),
        cell_value_mode="typed",
        include_cell_formats=include_cell_formats,
    )["BIFF"][0]

    assert row.c == {}
    assert row.cell_metadata is not None
    error_metadata = row.cell_metadata["0"]
    assert error_metadata.kind == "error"
    assert error_metadata.error == xlrd.error_text_from_code[error_code]
    assert error_metadata.number_format == expected_number_format
