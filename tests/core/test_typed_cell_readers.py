from __future__ import annotations

from pathlib import Path
from types import SimpleNamespace
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.styles import NamedStyle
import pytest
import xlrd

from exstruct.core import cells
from exstruct.core.ooxml_session import OoxmlExtractionSession


def test_typed_ooxml_values_keep_source_types_and_cache_state(
    tmp_path: Path,
) -> None:
    path = tmp_path / "typed-values.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Typed"
    worksheet["A1"] = "00123"
    worksheet["B1"] = 123
    worksheet["C1"] = "NA"
    worksheet["D1"] = "NULL"
    worksheet["E1"] = "01.20"
    worksheet["F1"] = ""
    worksheet["G1"] = " "
    worksheet["H1"] = False
    worksheet["I1"] = 0
    worksheet["J1"] = "#N/A"
    worksheet["J1"].data_type = "s"
    worksheet["K1"] = "#N/A"
    worksheet["K1"].data_type = "e"
    worksheet["L1"] = "=1+1"
    worksheet["M1"] = 123
    worksheet["M1"].number_format = "00000"
    worksheet["N1"] = 45000
    worksheet["N1"].number_format = "yyyy-mm-dd"
    workbook.save(path)

    result = cells.extract_sheet_cells(path, cell_value_mode="typed")["Typed"][0]

    assert result.c["0"] == "00123" and isinstance(result.c["0"], str)
    assert result.c["1"] == 123 and isinstance(result.c["1"], int)
    assert result.c["2"] == "NA"
    assert result.c["3"] == "NULL"
    assert result.c["4"] == "01.20"
    assert result.c["5"] == ""
    assert result.c["6"] == " "
    assert result.c["7"] is False and isinstance(result.c["7"], bool)
    assert result.c["8"] == 0 and isinstance(result.c["8"], int)
    assert result.c["9"] == "#N/A"
    assert "10" not in result.c
    assert result.cell_metadata is not None
    assert result.cell_metadata["5"].kind == "text"
    assert result.cell_metadata["10"].kind == "error"
    assert result.cell_metadata["10"].error == "#N/A"
    assert result.cell_metadata["11"].kind == "formula"
    assert result.cell_metadata["11"].cache_status == "missing"
    assert result.cell_metadata["13"].kind == "date_serial"
    assert result.cell_metadata["13"].date_system == "1900"
    assert result.cell_metadata["13"].number_format == "yyyy-mm-dd"

    legacy = cells.extract_sheet_cells(path)["Typed"][0]
    assert legacy.c["0"] == 123
    assert "2" not in legacy.c and "3" not in legacy.c
    assert "5" not in legacy.c and "10" not in legacy.c


def test_typed_ooxml_uses_cell_row_and_column_inherited_styles(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    path = tmp_path / "inherited-cell-formats.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    row_date = NamedStyle(name="row-date", number_format="yyyy-mm-dd")
    column_date = NamedStyle(name="column-date", number_format="dd/mm/yyyy")
    column_code = NamedStyle(name="column-code", number_format="00000")
    workbook.add_named_style(row_date)
    workbook.add_named_style(column_date)
    workbook.add_named_style(column_code)
    worksheet.row_dimensions[2]._style = row_date._style
    worksheet.column_dimensions["C"]._style = column_date._style
    worksheet.column_dimensions["D"]._style = column_code._style
    worksheet["A2"] = 45000
    worksheet["C3"] = 45001
    worksheet["D3"] = 123
    workbook.save(path)

    # The normal rich OOXML reader can reject non-cell styles. Typed extraction
    # reads just worksheet cell/style evidence and must still succeed.
    def reject_full_reader(*_args: object, **_kwargs: object) -> None:
        raise ValueError("simulated unsupported rich OOXML feature")

    monkeypatch.setattr(OoxmlExtractionSession, "_read_sheet", reject_full_reader)
    with ZipFile(path) as archive:
        sheet_xml = archive.read("xl/worksheets/sheet1.xml").decode("utf-8")
    assert 'customFormat="1"' in sheet_xml
    assert 'style="2"' in sheet_xml or 'style="3"' in sheet_xml

    rows = cells.extract_sheet_cells(
        path, cell_value_mode="typed", include_cell_formats=True
    )["Sheet"]
    by_row = {row.r: row for row in rows}
    row_cell = by_row[2]
    assert row_cell.c["0"] == 45000
    assert row_cell.cell_metadata is not None
    assert row_cell.cell_metadata["0"].kind == "date_serial"
    assert row_cell.cell_metadata["0"].number_format == "yyyy-mm-dd"

    inherited_column = by_row[3]
    assert inherited_column.cell_metadata is not None
    assert inherited_column.cell_metadata["2"].kind == "date_serial"
    assert inherited_column.cell_metadata["2"].number_format == "dd/mm/yyyy"
    assert inherited_column.cell_metadata["3"].kind == "number"
    assert inherited_column.cell_metadata["3"].number_format == "00000"


def test_typed_biff_uses_source_types_formats_and_date_system(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    error_code = next(iter(xlrd.error_text_from_code))
    source_cells = [
        SimpleNamespace(ctype=xlrd.XL_CELL_EMPTY, value="", xf_index=0),
        SimpleNamespace(ctype=xlrd.XL_CELL_TEXT, value="00123", xf_index=0),
        SimpleNamespace(ctype=xlrd.XL_CELL_TEXT, value="NA", xf_index=0),
        SimpleNamespace(ctype=xlrd.XL_CELL_TEXT, value="", xf_index=0),
        SimpleNamespace(ctype=xlrd.XL_CELL_NUMBER, value=0.0, xf_index=0),
        SimpleNamespace(ctype=xlrd.XL_CELL_BOOLEAN, value=0, xf_index=0),
        SimpleNamespace(ctype=xlrd.XL_CELL_DATE, value=45000.5, xf_index=0),
        SimpleNamespace(ctype=xlrd.XL_CELL_ERROR, value=error_code, xf_index=0),
    ]
    sheet = SimpleNamespace(nrows=1, name="BIFF", row=lambda _index: source_cells)
    book = SimpleNamespace(
        datemode=1,
        xf_list=[SimpleNamespace(format_key=14)],
        format_map={14: SimpleNamespace(format_str="yyyy-mm-dd hh:mm")},
        sheets=lambda: [sheet],
        released=False,
        release_resources=lambda: None,
    )
    seen: dict[str, object] = {}

    def open_workbook(
        _path: str, *, on_demand: bool, formatting_info: bool
    ) -> SimpleNamespace:
        seen["on_demand"] = on_demand
        seen["formatting_info"] = formatting_info
        return book

    monkeypatch.setattr(xlrd, "open_workbook", open_workbook)
    result = cells._extract_sheet_cells_xls(
        Path("synthetic.xls"), cell_value_mode="typed"
    )["BIFF"][0]

    assert seen == {"on_demand": True, "formatting_info": True}
    assert result.c == {
        "1": "00123",
        "2": "NA",
        "3": "",
        "4": 0,
        "5": False,
        "6": 45000.5,
    }
    assert result.cell_metadata is not None
    assert result.cell_metadata["3"].kind == "text"
    assert result.cell_metadata["6"].kind == "date_serial"
    assert result.cell_metadata["6"].date_system == "1904"
    assert result.cell_metadata["6"].number_format == "yyyy-mm-dd hh:mm"
    assert result.cell_metadata["7"].kind == "error"
    assert result.cell_metadata["7"].error == xlrd.error_text_from_code[error_code]


def test_typed_biff_reads_the_existing_sample_workbook() -> None:
    path = Path(__file__).parents[1] / "assets" / "sample.xls"
    source = xlrd.open_workbook(str(path), on_demand=True, formatting_info=True)
    try:
        first_sheet = source.sheet_by_index(0)
        source_row, source_column, source_cell = next(
            (row_index, column, cell)
            for row_index in range(first_sheet.nrows)
            for column, cell in enumerate(first_sheet.row(row_index))
            if cell.ctype not in {xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK}
        )
        extracted = cells.extract_sheet_cells(path, cell_value_mode="typed")
        actual_row = next(
            row for row in extracted[first_sheet.name] if row.r == source_row + 1
        )
        assert actual_row.c[str(source_column)] == source_cell.value
        assert isinstance(actual_row.c[str(source_column)], str)
    finally:
        source.release_resources()
