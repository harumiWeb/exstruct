"""A result-type hint must not fabricate a formula's missing cached value."""

from __future__ import annotations

from pathlib import Path
from zipfile import ZipFile

import pytest
from tests.typed_cell_fixture import make_typed_cell_workbook

from exstruct import extract_workbook


@pytest.mark.parametrize("kind", ["n", "b", "e", "d", "s", "str"])
@pytest.mark.parametrize("cache", ["", "<v/>"])
def test_formula_cache_absence_is_independent_of_result_type(
    tmp_path: Path, kind: str, cache: str
) -> None:
    path = make_typed_cell_workbook(tmp_path / "source.xlsx")
    with ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    worksheet = parts["xl/worksheets/sheet1.xml"].decode("utf-8")
    original = '<c r="I4"><f>1+2</f></c>'
    assert original in worksheet
    worksheet = worksheet.replace(
        original, f'<c r="I4" t="{kind}"><f>1+2</f>{cache}</c>'
    )
    parts["xl/worksheets/sheet1.xml"] = worksheet.encode("utf-8")
    modified = tmp_path / "uncached.xlsx"
    with ZipFile(modified, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)

    workbook = extract_workbook(modified, mode="light", cell_value_mode="typed")
    row = next(row for row in workbook["Probe"].rows if row.r == 4)
    assert row.cell_metadata is not None
    if kind == "str" and cache:
        assert row.c["8"] == ""
        assert row.cell_metadata["8"].kind == "text"
        assert row.cell_metadata["8"].cache_status is None
        return
    assert "8" not in row.c
    assert row.cell_metadata["8"].kind == "formula"
    assert row.cell_metadata["8"].cache_status == "missing"
    assert row.cell_metadata["8"].error is None
