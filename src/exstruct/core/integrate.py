"""High-level workbook extraction entry points."""

from __future__ import annotations

from pathlib import Path
from typing import Literal, TypedDict

from ..constraints import validate_libreoffice_extraction_request
from ..models import WorkbookData
from .pipeline import resolve_extraction_inputs, run_extraction_pipeline


class _CellValueOptionKwargs(TypedDict, total=False):
    cell_value_mode: Literal["legacy", "typed"]
    include_cell_formats: bool


def extract_workbook(  # noqa: C901
    file_path: str | Path,
    mode: Literal["light", "libreoffice", "standard", "verbose"] = "standard",
    *,
    include_cell_links: bool | None = None,
    include_print_areas: bool | None = None,
    include_auto_page_breaks: bool = False,
    include_colors_map: bool | None = None,
    include_default_background: bool = False,
    ignore_colors: set[str] | None = None,
    include_formulas_map: bool | None = None,
    include_merged_cells: bool | None = None,
    include_merged_values_in_rows: bool = True,
    cell_value_mode: Literal["legacy", "typed"] = "legacy",
    include_cell_formats: bool = False,
) -> WorkbookData:
    """
    Extract a workbook into a structured WorkbookData representation.

    May fall back to cells+tables extraction if Excel COM automation is unavailable.

    Parameters:
        file_path (str | Path): Path to the workbook file.
        mode (Literal['light', 'libreoffice', 'standard', 'verbose']): Extraction mode that controls detail level.
        include_cell_links (bool | None): Include cell hyperlinks; `None` uses mode defaults.
        include_print_areas (bool | None): Include print areas; `None` defaults to True.
        include_auto_page_breaks (bool): Include automatic page break information.
        include_colors_map (bool | None): Include a colors map; `None` uses mode defaults.
        include_default_background (bool): Include default background color when present.
        ignore_colors (set[str] | None): Set of color keys to ignore during color mapping.
        include_formulas_map (bool | None): Include a map of cell formulas; `None` uses mode defaults.
        include_merged_cells (bool | None): Include merged cell ranges; `None` uses mode defaults.
        include_merged_values_in_rows (bool): Preserve merged cell values in row-wise output.

    Returns:
        WorkbookData: The extracted workbook representation.

    Raises:
        ConfigError: If `mode="libreoffice"` is used with auto page-break extraction.
        ValueError: If `mode` is not one of "light", "libreoffice", "standard", or "verbose".
    """
    normalized_file_path = validate_libreoffice_extraction_request(
        file_path,
        mode=mode,
        include_auto_page_breaks=include_auto_page_breaks,
    )
    if cell_value_mode not in {"legacy", "typed"}:
        raise ValueError(f"Unsupported cell value mode: {cell_value_mode}")
    if include_cell_formats and cell_value_mode != "typed":
        raise ValueError("include_cell_formats requires cell_value_mode='typed'")

    optional_cell_options: _CellValueOptionKwargs = {}
    if cell_value_mode != "legacy" or include_cell_formats:
        optional_cell_options = {
            "cell_value_mode": cell_value_mode,
            "include_cell_formats": include_cell_formats,
        }
    inputs = resolve_extraction_inputs(
        normalized_file_path,
        mode=mode,
        include_cell_links=include_cell_links,
        include_print_areas=include_print_areas,
        include_auto_page_breaks=include_auto_page_breaks,
        include_colors_map=include_colors_map,
        include_default_background=include_default_background,
        ignore_colors=ignore_colors,
        include_formulas_map=include_formulas_map,
        include_merged_cells=include_merged_cells,
        include_merged_values_in_rows=include_merged_values_in_rows,
        **optional_cell_options,
    )
    result = run_extraction_pipeline(inputs)
    return result.workbook
