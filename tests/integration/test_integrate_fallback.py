from pathlib import Path
from types import SimpleNamespace
from typing import Never

from _pytest.monkeypatch import MonkeyPatch
from openpyxl import Workbook

from exstruct.core import integrate
from exstruct.models import CellRow


def test_extract_workbook_fallback_on_com_failure(
    monkeypatch: MonkeyPatch, tmp_path: Path
) -> None:
    # create a tiny workbook
    xlsx = tmp_path / "sample.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["A", "B"])
    ws.append([1, 2])
    from openpyxl.worksheet.table import Table

    ws.add_table(Table(displayName="Table1", ref="A1:B2"))
    wb.save(xlsx)
    wb.close()

    def boom(_path: Path, *args: object, **kwargs: object) -> Never:
        raise RuntimeError("COM unavailable")

    monkeypatch.setattr("exstruct.core.pipeline.xlwings_workbook", boom)
    result = integrate.extract_workbook(xlsx, mode="standard")
    assert result.sheets["Sheet1"].shapes == []
    assert result.sheets["Sheet1"].charts == []
    # table_candidates populated via openpyxl detection fallback
    assert result.sheets["Sheet1"].table_candidates


def test_extract_workbook_fallback_includes_print_areas(
    monkeypatch: MonkeyPatch, tmp_path: Path
) -> None:
    xlsx = tmp_path / "print_area.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["A", "B"])
    ws.append([1, 2])
    ws.print_area = "A1:B2"
    wb.save(xlsx)
    wb.close()

    def boom(_path: Path, *args: object, **kwargs: object) -> Never:
        raise RuntimeError("COM unavailable")

    monkeypatch.setattr("exstruct.core.pipeline.xlwings_workbook", boom)
    result = integrate.extract_workbook(xlsx, mode="standard")
    assert result.sheets["Sheet1"].print_areas


def test_extract_workbook_with_links(monkeypatch: MonkeyPatch, tmp_path: Path) -> None:
    # create workbook with hyperlink
    path = tmp_path / "links.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    cell = ws["A1"]
    cell.value = "click"
    cell.hyperlink = "http://example.com"
    wb.save(path)
    wb.close()

    def _raise(*_args: object, **_kwargs: object) -> Never:
        raise RuntimeError("no COM")

    monkeypatch.setattr("exstruct.core.pipeline.xlwings_workbook", _raise)

    result = integrate.extract_workbook(path, mode="standard", include_cell_links=True)
    row = result.sheets["Sheet1"].rows[0]
    assert isinstance(row, CellRow)
    assert row.links == {"0": "http://example.com"}


def test_extract_workbook_forwards_typed_cell_options(
    monkeypatch: MonkeyPatch, tmp_path: Path
) -> None:
    path = tmp_path / "typed.xlsx"
    path.write_bytes(b"workbook")
    captured: dict[str, object] = {}
    expected = object()

    def _resolve(_path: Path, **kwargs: object) -> object:
        captured.update(kwargs)
        return object()

    def _run(_inputs: object) -> SimpleNamespace:
        return SimpleNamespace(workbook=expected)

    monkeypatch.setattr(integrate, "resolve_extraction_inputs", _resolve)
    monkeypatch.setattr(integrate, "run_extraction_pipeline", _run)
    assert (
        integrate.extract_workbook(
            path,
            mode="light",
            cell_value_mode="typed",
            include_cell_formats=True,
        )
        is expected
    )
    assert captured["cell_value_mode"] == "typed"
    assert captured["include_cell_formats"] is True
