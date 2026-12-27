"""Openpyxl backend for Excel workbook extraction."""

from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass
import logging
from pathlib import Path
import sys
from typing import Any, Literal, cast

from ...models import PrintArea
from .. import cells
from ..cells import (
    WorkbookColorsMap,
    WorkbookFormulasMap,
    detect_tables_openpyxl as detect_tables_openpyxl,
    extract_sheet_cells as extract_sheet_cells,
    extract_sheet_cells_with_links as extract_sheet_cells_with_links,
    extract_sheet_colors_map as extract_sheet_colors_map,
    extract_sheet_formulas_map as extract_sheet_formulas_map,
    extract_sheet_merged_cells as extract_sheet_merged_cells,
)
from ..openpyxl_session import OpenpyxlExtractionSession
from ..ranges import parse_range_zero_based
from ..typed_cells import validate_cell_value_options
from ..workbook import openpyxl_workbook as openpyxl_workbook
from .base import CellData, MergedCellData, PrintAreaData

logger = logging.getLogger(__name__)

_DEFAULT_OPENPYXL_WORKBOOK = openpyxl_workbook
_DEFAULT_HELPERS: dict[str, Callable[..., Any]] = {
    "extract_sheet_cells": extract_sheet_cells,
    "extract_sheet_cells_with_links": extract_sheet_cells_with_links,
    "extract_sheet_colors_map": extract_sheet_colors_map,
    "extract_sheet_formulas_map": extract_sheet_formulas_map,
    "extract_sheet_merged_cells": extract_sheet_merged_cells,
    "detect_tables_openpyxl": detect_tables_openpyxl,
}


def _helper(name: str) -> Callable[..., Any]:
    """Resolve live legacy overrides, with backend aliases taking precedence."""
    current = getattr(sys.modules[__name__], name)
    if current is not _DEFAULT_HELPERS[name]:
        return cast(Callable[..., Any], current)
    return cast(Callable[..., Any], getattr(cells, name))


def _use_session(name: str, session: OpenpyxlExtractionSession | None) -> bool:
    """Honor overrides on both legacy module and backend helper surfaces."""
    return (
        session is not None
        and getattr(sys.modules[__name__], name) is _DEFAULT_HELPERS[name]
        and getattr(cells, name) is _DEFAULT_HELPERS[name]
    )


@dataclass(frozen=True)
class OpenpyxlBackend:
    """Openpyxl-based backend for extraction tasks.

    Attributes:
        file_path: Path to the workbook file.
    """

    file_path: Path
    session: OpenpyxlExtractionSession | None = None

    def extract_cells(
        self,
        *,
        include_links: bool,
        cell_value_mode: str = "legacy",
        include_cell_formats: bool = False,
    ) -> CellData:
        """Extract cell rows from the workbook.

        Args:
            include_links: Whether to include hyperlinks.

        Returns:
            Mapping of sheet name to cell rows.
        """
        cell_value_mode = validate_cell_value_options(
            cell_value_mode, include_cell_formats
        )
        helper = (
            "extract_sheet_cells_with_links" if include_links else "extract_sheet_cells"
        )
        if cell_value_mode == "typed":
            return cast(
                CellData,
                _helper(helper)(
                    self.file_path,
                    cell_value_mode=cell_value_mode,
                    include_cell_formats=include_cell_formats,
                ),
            )
        if include_cell_formats:
            raise ValueError("include_cell_formats requires cell_value_mode='typed'")
        if (
            self.session is not None
            and self.file_path.suffix.lower() in {".xlsx", ".xlsm"}
            and _use_session(helper, self.session)
        ):
            return {
                ws.title: cells.extract_sheet_cells_openpyxl_ws(
                    ws, include_links=include_links
                )
                for ws in self.session.workbook().worksheets
            }
        return cast(CellData, _helper(helper)(self.file_path))

    def extract_print_areas(self) -> PrintAreaData:
        """Extract print areas per sheet using openpyxl defined names.

        Returns:
            Mapping of sheet name to print area list.
        """
        try:
            if (
                self.session is not None
                and openpyxl_workbook is _DEFAULT_OPENPYXL_WORKBOOK
            ):
                wb = self.session.workbook()
                areas = _extract_print_areas_from_defined_names(wb)
                return areas or _extract_print_areas_from_sheet_props(wb)
            with openpyxl_workbook(
                self.file_path, data_only=True, read_only=False
            ) as wb:
                areas = _extract_print_areas_from_defined_names(wb)
                if not areas:
                    areas = _extract_print_areas_from_sheet_props(wb)
                return areas
        except Exception:
            return {}

    def extract_colors_map(
        self, *, include_default_background: bool, ignore_colors: set[str] | None
    ) -> WorkbookColorsMap | None:
        """Extract colors_map using openpyxl.

        Args:
            include_default_background: Whether to include default background colors.
            ignore_colors: Optional set of color keys to ignore.

        Returns:
            WorkbookColorsMap or None when extraction fails.
        """
        try:
            if self.session is not None and _use_session(
                "extract_sheet_colors_map", self.session
            ):
                return WorkbookColorsMap(
                    sheets={
                        ws.title: cells.extract_sheet_colors_map_ws(
                            ws,
                            include_default_background=include_default_background,
                            ignore_colors=ignore_colors,
                        )
                        for ws in self.session.workbook().worksheets
                    }
                )
            return cast(
                WorkbookColorsMap,
                _helper("extract_sheet_colors_map")(
                    self.file_path,
                    include_default_background=include_default_background,
                    ignore_colors=ignore_colors,
                ),
            )
        except Exception as exc:
            logger.warning(
                "Color map extraction failed; skipping colors_map. (%r)", exc
            )
            return None

    def extract_merged_cells(self) -> MergedCellData:
        """Extract merged cell ranges per sheet.

        Returns:
            Mapping of sheet name to merged cell ranges.
        """
        try:
            if self.session is not None and _use_session(
                "extract_sheet_merged_cells", self.session
            ):
                return {
                    ws.title: cells.extract_sheet_merged_cells_ws(ws)
                    for ws in self.session.workbook().worksheets
                }
            return cast(
                MergedCellData, _helper("extract_sheet_merged_cells")(self.file_path)
            )
        except Exception:
            return {}

    def extract_formulas_map(self) -> WorkbookFormulasMap | None:
        """
        Extract a mapping of workbook formulas for each sheet.

        Returns:
            WorkbookFormulasMap | None: A mapping from sheet name to its formulas, or `None` if extraction fails.
        """
        try:
            if self.session is not None and _use_session(
                "extract_sheet_formulas_map", self.session
            ):
                return WorkbookFormulasMap(
                    sheets={
                        ws.title: cells.extract_sheet_formulas_map_ws(ws)
                        for ws in self.session.workbook(data_only=False).worksheets
                    }
                )
            return cast(
                WorkbookFormulasMap,
                _helper("extract_sheet_formulas_map")(self.file_path),
            )
        except Exception as exc:
            logger.warning(
                "Formula map extraction failed; skipping formulas_map. (%r)", exc
            )
            return None

    def detect_tables(
        self,
        sheet_name: str,
        *,
        mode: Literal["light", "libreoffice", "standard", "verbose"] = "standard",
    ) -> list[str]:
        """
        Detects table candidate ranges within the specified worksheet.

        Parameters:
            sheet_name (str): Name of the worksheet to analyze for table candidates.
            mode (Literal["light", "libreoffice", "standard", "verbose"]): Extraction mode, used to
                adjust scan limits in openpyxl-based detection.

        Returns:
            list[str]: Detected table candidate ranges as A1-style range strings; empty list if none are found or detection fails.
        """
        try:
            if self.session is not None and _use_session(
                "detect_tables_openpyxl", self.session
            ):
                return cells.detect_tables_openpyxl_ws(
                    self.session.workbook()[sheet_name], mode=mode
                )
            return cast(
                list[str],
                _helper("detect_tables_openpyxl")(
                    self.file_path, sheet_name, mode=mode
                ),
            )
        except Exception:
            return []


def _extract_print_areas_from_defined_names(workbook: object) -> PrintAreaData:
    """Extract print areas from defined names in an openpyxl workbook.

    Args:
        workbook: openpyxl workbook instance.

    Returns:
        Mapping of sheet name to print area list.
    """
    defined = getattr(workbook, "defined_names", None)
    if defined is None:
        return {}
    defined_area = defined.get("_xlnm.Print_Area")
    if not defined_area:
        return {}

    areas: PrintAreaData = {}
    sheetnames = set(getattr(workbook, "sheetnames", []))
    for sheet_name, range_str in defined_area.destinations:
        if sheet_name not in sheetnames:
            continue
        _append_print_areas(areas, sheet_name, str(range_str))
    return areas


def _extract_print_areas_from_sheet_props(workbook: object) -> PrintAreaData:
    """Extract print areas from sheet-level print area properties.

    Args:
        workbook: openpyxl workbook instance.

    Returns:
        Mapping of sheet name to print area list.
    """
    areas: PrintAreaData = {}
    worksheets = getattr(workbook, "worksheets", [])
    for ws in worksheets:
        pa = getattr(ws, "_print_area", None)
        if not pa:
            continue
        _append_print_areas(areas, str(getattr(ws, "title", "")), str(pa))
    return areas


def _append_print_areas(areas: PrintAreaData, sheet_name: str, range_str: str) -> None:
    """Append parsed print areas to the mapping.

    Args:
        areas: Mapping to update.
        sheet_name: Target sheet name.
        range_str: Raw range string, possibly comma-separated.
    """
    for part in str(range_str).split(","):
        parsed = _parse_print_area_range(part)
        if not parsed:
            continue
        r1, c1, r2, c2 = parsed
        areas.setdefault(sheet_name, []).append(
            PrintArea(r1=r1 + 1, c1=c1, r2=r2 + 1, c2=c2)
        )


def _parse_print_area_range(range_str: str) -> tuple[int, int, int, int] | None:
    """Parse an Excel range string into zero-based coordinates.

    Args:
        range_str: Excel range string.

    Returns:
        Zero-based (r1, c1, r2, c2) tuple or None on failure.
    """
    bounds = parse_range_zero_based(range_str)
    if bounds is None:
        return None
    return (bounds.r1, bounds.c1, bounds.r2, bounds.c2)
