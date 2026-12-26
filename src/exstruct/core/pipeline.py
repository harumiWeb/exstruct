"""Pipeline orchestration for workbook extraction."""

from __future__ import annotations

from collections.abc import Callable, Sequence
from dataclasses import dataclass, field
from inspect import unwrap
import logging
import os
from pathlib import Path
import sys
import time
from typing import TYPE_CHECKING, Any, Literal, overload

from ..errors import FallbackReason
from ..models import (
    Arrow,
    CellRow,
    Chart,
    PrintArea,
    Shape,
    SmartArt,
    WorkbookData,
)
from . import cells as cell_helpers, workbook as workbook_helpers
from ._lazy import LazyModule
from .backends.base import RichBackend
from .backends.ooxml_backend import OoxmlRichBackend
from .backends.openpyxl_backend import OpenpyxlBackend
from .cells import (
    MergedCellRange,
    WorkbookColorsMap,
    WorkbookFormulasMap,
    detect_tables,
    warn_once,
)
from .libreoffice import LibreOfficeUnavailableError
from .logging_utils import log_fallback
from .modeling import SheetRawData, WorkbookRawData, build_workbook_data
from .ooxml_session import OoxmlExtractionSession
from .openpyxl_session import OpenpyxlExtractionSession
from .workbook import xlwings_workbook

if TYPE_CHECKING:
    import xlwings as xw

    from .backends.com_backend import (
        ComBackend as ComBackend,
        ComRichBackend as ComRichBackend,
    )
    from .backends.libreoffice_backend import (
        LibreOfficeRichBackend as LibreOfficeRichBackend,
    )
else:
    xw = LazyModule("xlwings")


def __getattr__(name: str) -> Any:  # noqa: ANN401 - heterogeneous compatibility exports
    """Resolve backend compatibility exports only when explicitly requested."""
    from . import backends

    if name in {"ComBackend", "ComRichBackend", "LibreOfficeRichBackend"}:
        return getattr(backends, name)
    raise AttributeError(name)


@overload
def _backend_type(name: Literal["ComBackend"]) -> type[ComBackend]: ...


@overload
def _backend_type(name: Literal["ComRichBackend"]) -> type[ComRichBackend]: ...


@overload
def _backend_type(
    name: Literal["LibreOfficeRichBackend"],
) -> type[LibreOfficeRichBackend]: ...


def _backend_type(name: str) -> Any:  # noqa: ANN401 - heterogeneous compatibility exports
    """Honor explicitly overridden legacy aliases before lazy resolution."""
    return getattr(sys.modules[__name__], name)


def get_shapes_with_position(workbook: xw.Book, mode: str = "standard") -> ShapeData:
    """Forward to the live COM shape implementation, preserving overrides."""
    from . import shapes

    return shapes.get_shapes_with_position(workbook, mode=mode)


def get_charts(sheet: xw.Sheet, mode: ExtractionMode = "standard") -> list[Chart]:
    """Forward to the live COM chart implementation, preserving overrides."""
    from . import charts

    return charts.get_charts(sheet, mode=mode)


ExtractionMode = Literal["light", "libreoffice", "standard", "verbose"]
CellData = dict[str, list[CellRow]]
PrintAreaData = dict[str, list[PrintArea]]
MergedCellData = dict[str, list[MergedCellRange]]
ShapeData = dict[str, list[Shape | Arrow | SmartArt]]
ChartData = dict[str, list[Chart]]

logger = logging.getLogger(__name__)


@dataclass(frozen=True)
class ExtractionInputs:
    """Immutable inputs for pipeline steps.

    Attributes:
        file_path: Path to the Excel workbook.
        mode: Extraction mode (light/libreoffice/standard/verbose).
        include_cell_links: Whether to include cell hyperlinks.
        include_print_areas: Whether to include print areas.
        include_auto_page_breaks: Whether to include auto page breaks.
        include_colors_map: Whether to include background colors map.
        include_default_background: Whether to include default background color.
        ignore_colors: Optional set of color keys to ignore.
        include_formulas_map: Whether to include formulas map.
        use_com_for_formulas: Whether to use COM for formulas extraction.
        include_merged_cells: Whether to include merged cell ranges.
        include_merged_values_in_rows: Whether to keep merged values in rows.
    """

    file_path: Path
    mode: ExtractionMode
    include_cell_links: bool
    include_print_areas: bool
    include_auto_page_breaks: bool
    include_colors_map: bool
    include_default_background: bool
    ignore_colors: set[str] | None
    include_formulas_map: bool
    use_com_for_formulas: bool
    include_merged_cells: bool
    include_merged_values_in_rows: bool
    cell_value_mode: Literal["legacy", "typed"] = "legacy"
    include_cell_formats: bool = False


@dataclass
class ExtractionArtifacts:
    """Mutable artifacts collected by pipeline steps.

    Attributes:
        cell_data: Extracted cell rows per sheet.
        print_area_data: Extracted print areas per sheet.
        auto_page_break_data: Extracted auto page-break areas per sheet.
        formulas_map_data: Extracted formulas map for workbook sheets.
        colors_map_data: Extracted colors map for workbook sheets.
        shape_data: Extracted shapes per sheet.
        chart_data: Extracted charts per sheet.
        merged_cell_data: Extracted merged cell ranges per sheet.
    """

    cell_data: CellData = field(default_factory=dict)
    print_area_data: PrintAreaData = field(default_factory=dict)
    auto_page_break_data: PrintAreaData = field(default_factory=dict)
    formulas_map_data: WorkbookFormulasMap | None = None
    colors_map_data: WorkbookColorsMap | None = None
    shape_data: ShapeData = field(default_factory=dict)
    chart_data: ChartData = field(default_factory=dict)
    merged_cell_data: MergedCellData = field(default_factory=dict)
    openpyxl_session: OpenpyxlExtractionSession | None = field(
        default=None, repr=False, compare=False
    )


ExtractionStep = Callable[[ExtractionInputs, ExtractionArtifacts], None]
ComExtractionStep = Callable[[ExtractionInputs, ExtractionArtifacts, "xw.Book"], None]


@dataclass(frozen=True)
class PipelinePlan:
    """Resolved pipeline plan for an extraction run.

    Attributes:
        pre_com_steps: Ordered list of steps to run before COM access.
        com_steps: Ordered list of steps to run with COM access.
        use_com: Whether COM-based extraction should be attempted.
    """

    pre_com_steps: list[ExtractionStep]
    com_steps: list[ComExtractionStep]
    use_com: bool


@dataclass(frozen=True)
class StepConfig:
    """Configuration for a pipeline step.

    Attributes:
        name: Step name for debugging.
        step: Callable to execute.
        enabled: Predicate to include the step in the pipeline.
    """

    name: str
    step: ExtractionStep
    enabled: Callable[[ExtractionInputs], bool]


@dataclass(frozen=True)
class ComStepConfig:
    """Configuration for a COM pipeline step.

    Attributes:
        name: Step name for debugging.
        step: Callable to execute with COM workbook.
        enabled: Predicate to include the step in the pipeline.
    """

    name: str
    step: ComExtractionStep
    enabled: Callable[[ExtractionInputs], bool]


@dataclass
class PipelineState:
    """Mutable execution state for a pipeline run.

    Attributes:
        com_attempted: Whether COM access was attempted.
        com_succeeded: Whether COM steps completed successfully.
        fallback_reason: Optional fallback reason code.
    """

    com_attempted: bool = False
    com_succeeded: bool = False
    fallback_reason: FallbackReason | None = None


@dataclass(frozen=True)
class PipelineResult:
    """Result of a pipeline run.

    Attributes:
        workbook: Extracted workbook data.
        artifacts: Collected extraction artifacts.
        state: Pipeline execution state.
    """

    workbook: WorkbookData
    artifacts: ExtractionArtifacts
    state: PipelineState


def resolve_extraction_inputs(
    file_path: str | Path,
    *,
    mode: ExtractionMode,
    include_cell_links: bool | None,
    include_print_areas: bool | None,
    include_auto_page_breaks: bool,
    include_colors_map: bool | None,
    include_default_background: bool,
    ignore_colors: set[str] | None,
    include_formulas_map: bool | None,
    include_merged_cells: bool | None,
    include_merged_values_in_rows: bool,
    cell_value_mode: Literal["legacy", "typed"] = "legacy",
    include_cell_formats: bool = False,
) -> ExtractionInputs:
    """Resolve include flags and normalize inputs for the pipeline.

    Args:
        file_path: Workbook path (str or Path).
        mode: Extraction mode.
        include_cell_links: Whether to include hyperlinks; None uses mode defaults.
        include_print_areas: Whether to include print areas; None defaults to True.
        include_auto_page_breaks: Whether to include auto page breaks.
        include_colors_map: Whether to include background colors; None uses mode defaults.
        include_default_background: Include default background colors when colors_map is enabled.
        ignore_colors: Optional set of colors to ignore when colors_map is enabled.
        include_formulas_map: Whether to include formulas map; None uses mode defaults.
        include_merged_cells: Whether to include merged cell ranges; None uses mode defaults.
        include_merged_values_in_rows: Whether to keep merged values in rows.

    Returns:
        Resolved ExtractionInputs.

    Raises:
        ValueError: If an unsupported mode is provided.
    """
    allowed_modes: set[str] = {"light", "libreoffice", "standard", "verbose"}
    if mode not in allowed_modes:
        raise ValueError(f"Unsupported mode: {mode}")
    if cell_value_mode not in {"legacy", "typed"}:
        raise ValueError(f"Unsupported cell value mode: {cell_value_mode}")
    if include_cell_formats and cell_value_mode != "typed":
        raise ValueError("include_cell_formats requires cell_value_mode='typed'")

    normalized_file_path = file_path if isinstance(file_path, Path) else Path(file_path)
    file_suffix = normalized_file_path.suffix.lower()
    if mode == "libreoffice" and file_suffix == ".xls":
        raise ValueError(
            ".xls is not supported in libreoffice mode; use COM-backed "
            "standard/verbose or convert to .xlsx"
        )
    resolved_cell_links = (
        include_cell_links if include_cell_links is not None else mode == "verbose"
    )
    resolved_print_areas = (
        include_print_areas if include_print_areas is not None else True
    )
    resolved_colors_map = (
        include_colors_map if include_colors_map is not None else mode == "verbose"
    )
    resolved_default_background = (
        include_default_background if resolved_colors_map else False
    )
    resolved_ignore_colors = ignore_colors if resolved_colors_map else None
    if resolved_colors_map and resolved_ignore_colors is None:
        resolved_ignore_colors = set()
    resolved_formulas_map = (
        include_formulas_map if include_formulas_map is not None else mode == "verbose"
    )
    use_com_for_formulas = resolved_formulas_map and file_suffix == ".xls"
    if use_com_for_formulas:
        warn_once(
            f"xls-formulas-fallback::{normalized_file_path}",
            (
                f"File '{normalized_file_path.name}' is .xls (BIFF); openpyxl cannot "
                "read formulas. Falling back to COM-based extraction (slower)."
            ),
        )
    resolved_merged_cells = (
        include_merged_cells if include_merged_cells is not None else mode != "light"
    )
    if not include_merged_values_in_rows:
        resolved_merged_cells = True

    return ExtractionInputs(
        file_path=normalized_file_path,
        mode=mode,
        include_cell_links=resolved_cell_links,
        include_print_areas=resolved_print_areas,
        include_auto_page_breaks=include_auto_page_breaks,
        include_colors_map=resolved_colors_map,
        include_default_background=resolved_default_background,
        ignore_colors=resolved_ignore_colors,
        include_formulas_map=resolved_formulas_map,
        use_com_for_formulas=use_com_for_formulas,
        include_merged_cells=resolved_merged_cells,
        include_merged_values_in_rows=include_merged_values_in_rows,
        cell_value_mode=cell_value_mode,
        include_cell_formats=include_cell_formats,
    )


def build_pipeline_plan(inputs: ExtractionInputs) -> PipelinePlan:
    """
    Builds a pipeline plan describing which pre-COM and COM extraction steps to run for the given resolved inputs.

    Parameters:
        inputs (ExtractionInputs): Resolved extraction configuration (including mode and COM/formulas flags).

    Returns:
        PipelinePlan: Plan containing ordered `pre_com_steps`, ordered `com_steps`, and `use_com` set to true when the pipeline should use COM (when `mode` is "standard"/"verbose" or `use_com_for_formulas` is true).
    """
    return PipelinePlan(
        pre_com_steps=build_pre_com_pipeline(inputs),
        com_steps=build_com_pipeline(inputs),
        use_com=inputs.mode in {"standard", "verbose"} or inputs.use_com_for_formulas,
    )


def build_pre_com_pipeline(inputs: ExtractionInputs) -> list[ExtractionStep]:
    """Build pipeline steps that run before COM/Excel access.

    Args:
        inputs: Pipeline inputs describing extraction flags.

    Returns:
        Ordered list of extraction steps to run before COM.
    """
    step_table: dict[ExtractionMode, Sequence[StepConfig]] = {
        "light": (
            StepConfig(
                name="cells",
                step=step_extract_cells,
                enabled=lambda _inputs: True,
            ),
            StepConfig(
                name="print_areas_openpyxl",
                step=step_extract_print_areas_openpyxl,
                enabled=lambda _inputs: _inputs.include_print_areas,
            ),
            StepConfig(
                name="formulas_map_openpyxl",
                step=step_extract_formulas_map_openpyxl,
                enabled=lambda _inputs: (
                    _inputs.include_formulas_map and not _inputs.use_com_for_formulas
                ),
            ),
            StepConfig(
                name="colors_map_openpyxl",
                step=step_extract_colors_map_openpyxl,
                enabled=lambda _inputs: _inputs.include_colors_map,
            ),
            StepConfig(
                name="merged_cells_openpyxl",
                step=step_extract_merged_cells_openpyxl,
                enabled=lambda _inputs: _inputs.include_merged_cells,
            ),
        ),
        "libreoffice": (
            StepConfig(
                name="cells",
                step=step_extract_cells,
                enabled=lambda _inputs: True,
            ),
            StepConfig(
                name="print_areas_openpyxl",
                step=step_extract_print_areas_openpyxl,
                enabled=lambda _inputs: _inputs.include_print_areas,
            ),
            StepConfig(
                name="formulas_map_openpyxl",
                step=step_extract_formulas_map_openpyxl,
                enabled=lambda _inputs: (
                    _inputs.include_formulas_map and not _inputs.use_com_for_formulas
                ),
            ),
            StepConfig(
                name="colors_map_openpyxl",
                step=step_extract_colors_map_openpyxl,
                enabled=lambda _inputs: _inputs.include_colors_map,
            ),
            StepConfig(
                name="merged_cells_openpyxl",
                step=step_extract_merged_cells_openpyxl,
                enabled=lambda _inputs: _inputs.include_merged_cells,
            ),
        ),
        "standard": (
            StepConfig(
                name="cells",
                step=step_extract_cells,
                enabled=lambda _inputs: True,
            ),
            StepConfig(
                name="print_areas_openpyxl",
                step=step_extract_print_areas_openpyxl,
                enabled=lambda _inputs: _inputs.include_print_areas,
            ),
            StepConfig(
                name="formulas_map_openpyxl",
                step=step_extract_formulas_map_openpyxl,
                enabled=lambda _inputs: (
                    _inputs.include_formulas_map and not _inputs.use_com_for_formulas
                ),
            ),
            StepConfig(
                name="colors_map_openpyxl_if_skip_com",
                step=step_extract_colors_map_openpyxl,
                enabled=lambda _inputs: (
                    _inputs.include_colors_map and bool(os.getenv("SKIP_COM_TESTS"))
                ),
            ),
            StepConfig(
                name="merged_cells_openpyxl",
                step=step_extract_merged_cells_openpyxl,
                enabled=lambda _inputs: _inputs.include_merged_cells,
            ),
        ),
        "verbose": (
            StepConfig(
                name="cells",
                step=step_extract_cells,
                enabled=lambda _inputs: True,
            ),
            StepConfig(
                name="print_areas_openpyxl",
                step=step_extract_print_areas_openpyxl,
                enabled=lambda _inputs: _inputs.include_print_areas,
            ),
            StepConfig(
                name="formulas_map_openpyxl",
                step=step_extract_formulas_map_openpyxl,
                enabled=lambda _inputs: (
                    _inputs.include_formulas_map and not _inputs.use_com_for_formulas
                ),
            ),
            StepConfig(
                name="colors_map_openpyxl_if_skip_com",
                step=step_extract_colors_map_openpyxl,
                enabled=lambda _inputs: (
                    _inputs.include_colors_map and bool(os.getenv("SKIP_COM_TESTS"))
                ),
            ),
            StepConfig(
                name="merged_cells_openpyxl",
                step=step_extract_merged_cells_openpyxl,
                enabled=lambda _inputs: _inputs.include_merged_cells,
            ),
        ),
    }
    steps: list[ExtractionStep] = []
    for config in step_table[inputs.mode]:
        if config.enabled(inputs):
            steps.append(config.step)
    return steps


def build_com_pipeline(inputs: ExtractionInputs) -> list[ComExtractionStep]:
    """Build pipeline steps that require COM/Excel access.

    Args:
        inputs: Pipeline inputs describing extraction flags.

    Returns:
        Ordered list of COM extraction steps.
    """
    if inputs.mode not in {"standard", "verbose"} and not inputs.use_com_for_formulas:
        return []
    step_table: Sequence[ComStepConfig] = (
        ComStepConfig(
            name="shapes_com",
            step=step_extract_shapes_com,
            enabled=lambda _inputs: _inputs.mode in {"standard", "verbose"},
        ),
        ComStepConfig(
            name="charts_com",
            step=step_extract_charts_com,
            enabled=lambda _inputs: _inputs.mode in {"standard", "verbose"},
        ),
        ComStepConfig(
            name="print_areas_com",
            step=step_extract_print_areas_com,
            enabled=lambda _inputs: _inputs.include_print_areas,
        ),
        ComStepConfig(
            name="auto_page_breaks_com",
            step=step_extract_auto_page_breaks_com,
            enabled=lambda _inputs: _inputs.include_auto_page_breaks,
        ),
        ComStepConfig(
            name="formulas_map_com",
            step=step_extract_formulas_map_com,
            enabled=lambda _inputs: (
                _inputs.include_formulas_map and _inputs.use_com_for_formulas
            ),
        ),
        ComStepConfig(
            name="colors_map_com",
            step=step_extract_colors_map_com,
            enabled=lambda _inputs: _inputs.include_colors_map,
        ),
    )
    steps: list[ComExtractionStep] = []
    for config in step_table:
        if config.enabled(inputs):
            steps.append(config.step)
    return steps


def run_pipeline(
    steps: Sequence[ExtractionStep],
    inputs: ExtractionInputs,
    artifacts: ExtractionArtifacts,
) -> ExtractionArtifacts:
    """Run steps in order and return updated artifacts.

    Args:
        steps: Ordered extraction steps.
        inputs: Pipeline inputs.
        artifacts: Artifact container to update.

    Returns:
        Updated artifacts after running all steps.
    """
    for step in steps:
        _run_timed_step(step, inputs, artifacts)
    return artifacts


def run_com_pipeline(
    steps: Sequence[ComExtractionStep],
    inputs: ExtractionInputs,
    artifacts: ExtractionArtifacts,
    workbook: xw.Book,
) -> ExtractionArtifacts:
    """Run COM steps in order and return updated artifacts.

    Args:
        steps: Ordered COM extraction steps.
        inputs: Pipeline inputs.
        artifacts: Artifact container to update.
        workbook: xlwings workbook instance.

    Returns:
        Updated artifacts after running all COM steps.
    """
    for step in steps:
        _run_timed_com_step(step, inputs, artifacts, workbook)
    return artifacts


def _run_timed_step(
    step: ExtractionStep, inputs: ExtractionInputs, artifacts: ExtractionArtifacts
) -> None:
    """Run a pipeline step while logging its duration.

    Args:
        step: Pipeline step to execute.
        inputs: Pipeline inputs.
        artifacts: Artifact container to update.
    """
    start = time.monotonic()
    step(inputs, artifacts)
    elapsed = time.monotonic() - start
    logger.info("Pipeline step %s completed in %.2fs", step.__name__, elapsed)


def _run_timed_com_step(
    step: ComExtractionStep,
    inputs: ExtractionInputs,
    artifacts: ExtractionArtifacts,
    workbook: xw.Book,
) -> None:
    """Run a COM pipeline step while logging its duration.

    Args:
        step: COM pipeline step to execute.
        inputs: Pipeline inputs.
        artifacts: Artifact container to update.
        workbook: xlwings workbook instance.
    """
    start = time.monotonic()
    step(inputs, artifacts, workbook)
    elapsed = time.monotonic() - start
    logger.info("COM step %s completed in %.2fs", step.__name__, elapsed)


def step_extract_cells(
    inputs: ExtractionInputs, artifacts: ExtractionArtifacts
) -> None:
    """Extract cell rows, optionally including hyperlinks.

    Args:
        inputs: Pipeline inputs.
        artifacts: Artifact container to update.
    """
    backend = OpenpyxlBackend(inputs.file_path, session=artifacts.openpyxl_session)
    if inputs.cell_value_mode == "typed":
        artifacts.cell_data = backend.extract_cells(
            include_links=inputs.include_cell_links,
            cell_value_mode=inputs.cell_value_mode,
            include_cell_formats=inputs.include_cell_formats,
        )
    else:
        artifacts.cell_data = backend.extract_cells(
            include_links=inputs.include_cell_links
        )


def step_extract_print_areas_openpyxl(
    inputs: ExtractionInputs, artifacts: ExtractionArtifacts
) -> None:
    """
    Extract print areas from the workbook and populate artifacts.print_area_data.

    Parameters:
        inputs (ExtractionInputs): Pipeline inputs containing the file path and extraction options.
        artifacts (ExtractionArtifacts): Mutable artifact container; `artifacts.print_area_data` will be set to the extracted print area mapping.
    """
    backend = OpenpyxlBackend(inputs.file_path, session=artifacts.openpyxl_session)
    artifacts.print_area_data = backend.extract_print_areas()


def step_extract_formulas_map_openpyxl(
    inputs: ExtractionInputs, artifacts: ExtractionArtifacts
) -> None:
    """
    Populate artifacts.formulas_map_data by extracting workbook formulas using openpyxl.

    Attempts to extract a WorkbookFormulasMap from the file at inputs.file_path and stores it on artifacts.formulas_map_data. If extraction fails, a warning is logged and artifacts.formulas_map_data is left unchanged.

    Parameters:
        inputs (ExtractionInputs): Resolved pipeline inputs (provides file_path).
        artifacts (ExtractionArtifacts): Mutable container to receive the extracted formulas map.
    """
    backend = OpenpyxlBackend(inputs.file_path, session=artifacts.openpyxl_session)
    try:
        artifacts.formulas_map_data = backend.extract_formulas_map()
    except Exception as exc:
        logger.warning(
            "Failed to extract formulas_map via openpyxl. (%r)",
            exc,
        )


def step_extract_colors_map_openpyxl(
    inputs: ExtractionInputs, artifacts: ExtractionArtifacts
) -> None:
    """
    Extract the workbook colors map using openpyxl and store it on the artifacts.

    Sets artifacts.colors_map_data to the colors map extracted from inputs.file_path,
    respecting inputs.include_default_background and inputs.ignore_colors.
    """
    backend = OpenpyxlBackend(inputs.file_path, session=artifacts.openpyxl_session)
    artifacts.colors_map_data = backend.extract_colors_map(
        include_default_background=inputs.include_default_background,
        ignore_colors=inputs.ignore_colors,
    )


def step_extract_merged_cells_openpyxl(
    inputs: ExtractionInputs, artifacts: ExtractionArtifacts
) -> None:
    """Extract merged cell ranges via openpyxl.

    Args:
        inputs: Pipeline inputs.
        artifacts: Artifact container to update.
    """
    backend = OpenpyxlBackend(inputs.file_path, session=artifacts.openpyxl_session)
    artifacts.merged_cell_data = backend.extract_merged_cells()


def step_extract_shapes_com(
    inputs: ExtractionInputs, artifacts: ExtractionArtifacts, workbook: xw.Book
) -> None:
    """Extract shapes via COM.

    Args:
        inputs: Pipeline inputs.
        artifacts: Artifact container to update.
        workbook: xlwings workbook instance.
    """
    artifacts.shape_data = get_shapes_with_position(workbook, mode=inputs.mode)


def step_extract_charts_com(
    inputs: ExtractionInputs, artifacts: ExtractionArtifacts, workbook: xw.Book
) -> None:
    """Extract charts via COM.

    Args:
        inputs: Pipeline inputs.
        artifacts: Artifact container to update.
        workbook: xlwings workbook instance.
    """
    chart_data: ChartData = {}
    for sheet in workbook.sheets:
        chart_data[sheet.name] = get_charts(sheet, mode=inputs.mode)
    artifacts.chart_data = chart_data


def step_extract_print_areas_com(
    inputs: ExtractionInputs, artifacts: ExtractionArtifacts, workbook: xw.Book
) -> None:
    """Extract print areas via COM when openpyxl data is unavailable.

    Args:
        inputs: Pipeline inputs.
        artifacts: Artifact container to update.
        workbook: xlwings workbook instance.
    """

    backend_type = _backend_type("ComBackend")

    if artifacts.print_area_data:
        return
    artifacts.print_area_data = backend_type(workbook).extract_print_areas()


def step_extract_auto_page_breaks_com(
    inputs: ExtractionInputs, artifacts: ExtractionArtifacts, workbook: xw.Book
) -> None:
    """
    Extract auto page break information from a COM workbook and store it in the artifacts.

    Parameters:
        inputs (ExtractionInputs): Pipeline inputs that may influence extraction behavior.
        artifacts (ExtractionArtifacts): Mutable artifact container; updated with extracted data.
        workbook (xw.Book): xlwings COM workbook used to read auto page break settings.
    """

    backend_type = _backend_type("ComBackend")

    artifacts.auto_page_break_data = backend_type(workbook).extract_auto_page_breaks()


def step_extract_formulas_map_com(
    inputs: ExtractionInputs, artifacts: ExtractionArtifacts, workbook: xw.Book
) -> None:
    """
    Extract the workbook's formulas map via COM and store it into the artifacts.

    On success assigns the extracted WorkbookFormulasMap to artifacts.formulas_map_data.
    On failure leaves artifacts.formulas_map_data unchanged and logs a warning.

    Parameters:
        workbook (xlwings.Book): COM workbook to extract formulas from.
    """

    backend_type = _backend_type("ComBackend")

    try:
        artifacts.formulas_map_data = backend_type(workbook).extract_formulas_map()
    except Exception as exc:
        logger.warning(
            "Failed to extract formulas_map via COM. (%r)",
            exc,
        )


def step_extract_colors_map_com(
    inputs: ExtractionInputs, artifacts: ExtractionArtifacts, workbook: xw.Book
) -> None:
    """Extract colors_map via COM, falling back to openpyxl when needed.

    Args:
        inputs: Pipeline inputs.
        artifacts: Artifact container to update.
        workbook: xlwings workbook instance.
    """

    backend_type = _backend_type("ComBackend")

    # Preserve the minimal constructor surface of legacy backend overrides.
    native_module = sys.modules.get("exstruct.core.backends.com_backend")
    native_type = getattr(native_module, "ComBackend", None)
    if backend_type is native_type and artifacts.openpyxl_session is not None:
        backend = backend_type(workbook, session=artifacts.openpyxl_session)
    else:
        backend = backend_type(workbook)
    com_result = backend.extract_colors_map(
        include_default_background=inputs.include_default_background,
        ignore_colors=inputs.ignore_colors,
    )
    if com_result is not None:
        artifacts.colors_map_data = com_result
        return
    if artifacts.colors_map_data is None:
        artifacts.colors_map_data = OpenpyxlBackend(
            inputs.file_path, session=artifacts.openpyxl_session
        ).extract_colors_map(
            include_default_background=inputs.include_default_background,
            ignore_colors=inputs.ignore_colors,
        )


def _resolve_sheet_colors_map(
    colors_map_data: WorkbookColorsMap | None, sheet_name: str
) -> dict[str, list[tuple[int, int]]]:
    """
    Resolve the colors map for a given sheet.

    Parameters:
        colors_map_data (WorkbookColorsMap | None): Optional workbook-level colors map container.
        sheet_name (str): Name of the sheet to resolve.

    Returns:
        dict[str, list[tuple[int, int]]]: Mapping of color keys to lists of (start_col, end_col) intervals for the sheet; empty dict if no colors map is available for the workbook or sheet.
    """
    if not colors_map_data:
        return {}
    sheet_colors = colors_map_data.get_sheet(sheet_name)
    if sheet_colors is None:
        return {}
    return sheet_colors.colors_map


def _resolve_sheet_formulas_map(
    formulas_map_data: WorkbookFormulasMap | None, sheet_name: str
) -> dict[str, list[tuple[int, int]]]:
    """
    Get the formulas map for a named sheet from a workbook formulas container.

    Parameters:
        formulas_map_data: Optional workbook formulas map container; may be None.
        sheet_name: Name of the sheet to resolve formulas for.

    Returns:
        A mapping for the sheet (str -> list of (row, column) tuples) representing formula locations, or an empty dict if no data is available.
    """
    if not formulas_map_data:
        return {}
    sheet_formulas = formulas_map_data.get_sheet(sheet_name)
    if sheet_formulas is None:
        return {}
    return sheet_formulas.formulas_map


def _filter_rows_excluding_merged_values(
    rows: list[CellRow],
    merged_cells: list[MergedCellRange],
) -> list[CellRow]:
    """
    Filter out cell values that originate from merged-cell ranges.

    Parameters:
        rows (list[CellRow]): Extracted rows to filter.
        merged_cells (list[MergedCellRange]): Merged cell ranges to exclude values from.

    Returns:
        list[CellRow]: Rows where any cell whose column index falls inside a merged range has been removed.
        - Rows with no remaining cells are omitted.
        - Cell entries with non-integer column keys are preserved.
        - `links` are retained only for cells that remain; if a row has no links after filtering, `links` is set to None.
    """
    if not rows or not merged_cells:
        return rows
    intervals_by_row = _build_merged_row_intervals(merged_cells)
    if not intervals_by_row:
        return rows
    filtered_rows: list[CellRow] = []
    for row in rows:
        intervals = intervals_by_row.get(row.r)
        if not intervals:
            filtered_rows.append(row)
            continue
        filtered_cells: dict[str, int | float | str | bool] = {}
        for col_key, value in row.c.items():
            col_index = _safe_col_index(col_key)
            if col_index is None:
                filtered_cells[col_key] = value
                continue
            if not _col_in_intervals(col_index, intervals):
                filtered_cells[col_key] = value
        filtered_metadata = {
            key: metadata
            for key, metadata in (row.cell_metadata or {}).items()
            if (column := _safe_col_index(key)) is None
            or not _col_in_intervals(column, intervals)
        }
        if not filtered_cells and not filtered_metadata:
            continue
        filtered_links = None
        if row.links:
            filtered_links = {
                col_key: link
                for col_key, link in row.links.items()
                if col_key in filtered_cells or col_key in filtered_metadata
            }
            if not filtered_links:
                filtered_links = None
        filtered_rows.append(
            row.model_copy(
                update={
                    "c": filtered_cells,
                    "links": filtered_links,
                    "cell_metadata": filtered_metadata or None,
                }
            )
        )
    return filtered_rows


def _build_merged_row_intervals(
    merged_cells: list[MergedCellRange],
) -> dict[int, list[tuple[int, int]]]:
    """Build row -> merged column intervals lookup.

    Args:
        merged_cells: Merged cell ranges.

    Returns:
        Mapping of row index to merged column intervals.
    """
    intervals_by_row: dict[int, list[tuple[int, int]]] = {}
    for cell in merged_cells:
        for row in range(cell.r1, cell.r2 + 1):
            intervals_by_row.setdefault(row, []).append((cell.c1, cell.c2))
    for row, intervals in intervals_by_row.items():
        intervals_by_row[row] = _merge_intervals(intervals)
    return intervals_by_row


def _merge_intervals(intervals: list[tuple[int, int]]) -> list[tuple[int, int]]:
    """Merge overlapping or adjacent intervals."""
    if not intervals:
        return []
    sorted_intervals = sorted(intervals)
    merged: list[tuple[int, int]] = []
    current_start, current_end = sorted_intervals[0]
    for start, end in sorted_intervals[1:]:
        if start <= current_end + 1:
            current_end = max(current_end, end)
            continue
        merged.append((current_start, current_end))
        current_start, current_end = start, end
    merged.append((current_start, current_end))
    return merged


def _col_in_intervals(col_index: int, intervals: list[tuple[int, int]]) -> bool:
    """Check whether a column index falls in any interval."""
    for start, end in intervals:
        if col_index < start:
            return False
        if start <= col_index <= end:
            return True
    return False


def _safe_col_index(col_key: str) -> int | None:
    """Parse a column key to int, returning None on failure."""
    try:
        return int(col_key)
    except ValueError:
        return None


_DEFAULT_DETECT_TABLES = detect_tables


def collect_sheet_raw_data(
    *,
    cell_data: CellData,
    shape_data: ShapeData,
    chart_data: ChartData,
    merged_cell_data: MergedCellData,
    workbook: xw.Book,
    mode: ExtractionMode = "standard",
    include_merged_values_in_rows: bool,
    print_area_data: PrintAreaData | None = None,
    auto_page_break_data: PrintAreaData | None = None,
    formulas_map_data: WorkbookFormulasMap | None = None,
    colors_map_data: WorkbookColorsMap | None = None,
    openpyxl_session: OpenpyxlExtractionSession | None = None,
) -> dict[str, SheetRawData]:
    """
    Collect per-sheet raw extraction data and assemble SheetRawData for each sheet.

    For each sheet in cell_data this returns a SheetRawData containing rows (optionally excluding values contributed by merged cells), shapes, charts, detected table candidates, print/auto-print areas, per-sheet formulas map, per-sheet colors map, and merged cell ranges.

    Parameters:
        cell_data (CellData): Extracted cell rows keyed by sheet name.
        shape_data (ShapeData): Extracted shapes keyed by sheet name.
        chart_data (ChartData): Extracted charts keyed by sheet name.
        merged_cell_data (MergedCellData): Merged cell ranges keyed by sheet name.
        workbook (xw.Book): xlwings workbook used to resolve sheets and detect tables.
        mode (ExtractionMode): Extraction mode used for table detection and row shaping.
        include_merged_values_in_rows (bool): If False, remove values that originate from merged cells when building row data.
        print_area_data (PrintAreaData | None): Optional print areas keyed by sheet name.
        auto_page_break_data (PrintAreaData | None): Optional auto page-break areas keyed by sheet name.
        formulas_map_data (WorkbookFormulasMap | None): Optional per-sheet formulas map to include in SheetRawData.
        colors_map_data (WorkbookColorsMap | None): Optional per-sheet colors map to include in SheetRawData.

    Returns:
        dict[str, SheetRawData]: Mapping from sheet name to the assembled SheetRawData.
    """
    result: dict[str, SheetRawData] = {}
    for sheet_name, rows in cell_data.items():
        sheet = workbook.sheets[sheet_name]
        merged_cells = merged_cell_data.get(sheet_name, [])
        filtered_rows = (
            rows
            if include_merged_values_in_rows
            else _filter_rows_excluding_merged_values(rows, merged_cells)
        )
        sheet_raw = SheetRawData(
            rows=filtered_rows,
            shapes=shape_data.get(sheet_name, []),
            charts=chart_data.get(sheet_name, []),
            table_candidates=(
                detect_tables(sheet, mode=mode, openpyxl_session=openpyxl_session)
                if openpyxl_session is not None
                and unwrap(detect_tables) is _DEFAULT_DETECT_TABLES
                else detect_tables(sheet, mode=mode)
            ),
            print_areas=print_area_data.get(sheet_name, []) if print_area_data else [],
            auto_print_areas=auto_page_break_data.get(sheet_name, [])
            if auto_page_break_data
            else [],
            formulas_map=_resolve_sheet_formulas_map(formulas_map_data, sheet_name),
            colors_map=_resolve_sheet_colors_map(colors_map_data, sheet_name),
            merged_cells=merged_cells,
        )
        result[sheet_name] = sheet_raw
    return result


def resolve_rich_backend(
    *,
    inputs: ExtractionInputs,
    workbook: xw.Book | None = None,
) -> RichBackend:
    """Resolve the rich extraction backend for the requested mode."""

    if inputs.mode == "light":
        return OoxmlRichBackend(inputs.file_path)
    if inputs.mode == "libreoffice":
        return _backend_type("LibreOfficeRichBackend")(inputs.file_path)
    if workbook is None:
        raise ValueError("COM workbook is required for COM-backed rich extraction.")
    return _backend_type("ComRichBackend")(workbook)


def _run_light_pipeline(
    *,
    inputs: ExtractionInputs,
    artifacts: ExtractionArtifacts,
    state: PipelineState,
    fallback: Callable[..., PipelineResult],
) -> PipelineResult:
    """Run the pure-Python OOXML rich baseline for light mode."""

    try:
        rich_backend = resolve_rich_backend(inputs=inputs)
        artifacts.shape_data = rich_backend.extract_shapes(mode="light")
    except Exception as exc:
        return fallback(
            f"Light OOXML rich extraction failed ({exc!r}).",
            FallbackReason.LIGHT_PIPELINE_FAILED,
        )
    try:
        artifacts.chart_data = rich_backend.extract_charts(mode="light")
    except Exception as exc:
        return fallback(
            f"Light OOXML rich extraction failed ({exc!r}).",
            FallbackReason.LIGHT_PIPELINE_FAILED,
            include_rich_artifacts=True,
        )
    workbook = build_cells_tables_workbook(
        inputs=inputs,
        artifacts=artifacts,
        reason="Light pipeline completed.",
        include_rich_artifacts=True,
    )
    return PipelineResult(workbook=workbook, artifacts=artifacts, state=state)


def _run_libreoffice_pipeline(
    *,
    inputs: ExtractionInputs,
    artifacts: ExtractionArtifacts,
    state: PipelineState,
    fallback: Callable[..., PipelineResult],
) -> PipelineResult:
    """Run LibreOffice rich extraction while preserving partial shape success."""

    baseline_backend = OoxmlRichBackend(inputs.file_path)
    try:
        artifacts.shape_data = baseline_backend.extract_shapes(mode="light")
    except Exception as exc:
        logger.warning(
            "Failed to seed OOXML shape baseline for %s before LibreOffice enrichment. (%r)",
            inputs.file_path,
            exc,
        )
    try:
        artifacts.chart_data = baseline_backend.extract_charts(mode="light")
    except Exception as exc:
        logger.warning(
            "Failed to seed OOXML chart baseline for %s before LibreOffice enrichment. (%r)",
            inputs.file_path,
            exc,
        )
    rich_mode: Literal["libreoffice"] = "libreoffice"
    try:
        rich_backend = resolve_rich_backend(inputs=inputs)
    except LibreOfficeUnavailableError as exc:
        return fallback(
            f"LibreOffice runtime is unavailable. ({exc!r})",
            FallbackReason.LIBREOFFICE_UNAVAILABLE,
            include_rich_artifacts=True,
        )
    except Exception as exc:
        return fallback(
            f"LibreOffice pipeline failed ({exc!r}).",
            FallbackReason.LIBREOFFICE_PIPELINE_FAILED,
            include_rich_artifacts=True,
        )
    try:
        artifacts.shape_data = rich_backend.extract_shapes(mode=rich_mode)
    except LibreOfficeUnavailableError as exc:
        return fallback(
            f"LibreOffice runtime is unavailable. ({exc!r})",
            FallbackReason.LIBREOFFICE_UNAVAILABLE,
            include_rich_artifacts=True,
        )
    except Exception as exc:
        return fallback(
            f"LibreOffice pipeline failed ({exc!r}).",
            FallbackReason.LIBREOFFICE_PIPELINE_FAILED,
            include_rich_artifacts=True,
        )
    try:
        artifacts.chart_data = rich_backend.extract_charts(mode=rich_mode)
    except LibreOfficeUnavailableError as exc:
        return fallback(
            f"LibreOffice runtime is unavailable. ({exc!r})",
            FallbackReason.LIBREOFFICE_UNAVAILABLE,
            include_rich_artifacts=True,
        )
    except Exception as exc:
        return fallback(
            f"LibreOffice pipeline failed ({exc!r}).",
            FallbackReason.LIBREOFFICE_PIPELINE_FAILED,
            include_rich_artifacts=True,
        )
    workbook = build_cells_tables_workbook(
        inputs=inputs,
        artifacts=artifacts,
        reason="LibreOffice pipeline completed.",
        include_rich_artifacts=True,
    )
    return PipelineResult(workbook=workbook, artifacts=artifacts, state=state)


def run_extraction_pipeline(inputs: ExtractionInputs) -> PipelineResult:
    """Prefer one direct OOXML session for light; restart compatibility on failure."""
    if inputs.mode != "light" or inputs.file_path.suffix.lower() not in {
        ".xlsx",
        ".xlsm",
    }:
        return _run_openpyxl_pipeline(inputs)
    reason = _ooxml_compatibility_reason(inputs)
    if reason is None:
        session = OoxmlExtractionSession(inputs.file_path)
        try:
            with session:
                return _run_ooxml_pipeline(inputs, session)
        except Exception as exc:
            reason = f"Direct OOXML extraction failed: {exc!r}"
        finally:
            session.close()
    log_fallback(
        logger,
        FallbackReason.OOXML_COMPATIBILITY,
        f"{reason}; restarting complete light extraction with openpyxl compatibility backend.",
    )
    result = _run_openpyxl_pipeline(inputs)
    if result.state.fallback_reason is None:
        result.state.fallback_reason = FallbackReason.OOXML_COMPATIBILITY
    return result


def _run_ooxml_pipeline(
    inputs: ExtractionInputs, session: OoxmlExtractionSession
) -> PipelineResult:
    """Build a complete light result inside the archive's ownership scope."""
    cell_data = (
        session.extract_cells(
            include_links=inputs.include_cell_links,
            cell_value_mode=inputs.cell_value_mode,
            include_cell_formats=inputs.include_cell_formats,
        )
        if inputs.cell_value_mode == "typed"
        else session.extract_cells(include_links=inputs.include_cell_links)
    )
    artifacts = ExtractionArtifacts(
        cell_data=cell_data,
        print_area_data=session.extract_print_areas()
        if inputs.include_print_areas
        else {},
        formulas_map_data=session.extract_formulas_map()
        if inputs.include_formulas_map
        else None,
        merged_cell_data=session.extract_merged_cells()
        if inputs.include_merged_cells
        else {},
    )
    backend = OoxmlRichBackend(inputs.file_path, session=session)
    artifacts.shape_data = backend.extract_shapes(mode="light")
    artifacts.chart_data = backend.extract_charts(mode="light")
    sheets: dict[str, SheetRawData] = {}
    for name, rows in artifacts.cell_data.items():
        merged = artifacts.merged_cell_data.get(name, [])
        sheets[name] = SheetRawData(
            rows=rows
            if inputs.include_merged_values_in_rows
            else _filter_rows_excluding_merged_values(rows, merged),
            shapes=artifacts.shape_data.get(name, []),
            charts=artifacts.chart_data.get(name, []),
            table_candidates=session.detect_tables(name, mode="light"),
            print_areas=artifacts.print_area_data.get(name, []),
            auto_print_areas=[],
            formulas_map=_resolve_sheet_formulas_map(artifacts.formulas_map_data, name),
            colors_map={},
            merged_cells=merged,
        )
    workbook = build_workbook_data(
        WorkbookRawData(book_name=inputs.file_path.name, sheets=sheets)
    )
    logger.info("Direct OOXML light extraction completed for %s", inputs.file_path)
    return PipelineResult(workbook=workbook, artifacts=artifacts, state=PipelineState())


def _run_openpyxl_pipeline(inputs: ExtractionInputs) -> PipelineResult:
    """Own compatibility workbook resources through final model construction."""
    session = OpenpyxlExtractionSession(inputs.file_path)
    try:
        with session:
            return _run_extraction_pipeline(inputs, session)
    finally:
        # Context managers do not invoke __exit__ when __enter__ raises.
        session.close()


def _run_extraction_pipeline(
    inputs: ExtractionInputs,
    session: OpenpyxlExtractionSession,
) -> PipelineResult:
    """
    Execute the configured extraction pipeline and produce the extraction result.

    Parameters:
        inputs (ExtractionInputs): Resolved pipeline inputs controlling which extraction steps run.

    Returns:
        PipelineResult: Contains the constructed workbook data, collected artifacts, and pipeline execution state (including COM attempt/success and any fallback reason).
    """
    plan = build_pipeline_plan(inputs)
    artifacts = run_pipeline(
        plan.pre_com_steps, inputs, ExtractionArtifacts(openpyxl_session=session)
    )
    state = PipelineState()

    def _fallback(
        message: str,
        reason: FallbackReason,
        *,
        include_rich_artifacts: bool = False,
    ) -> PipelineResult:
        """Run the fallback pipeline for non-COM extraction.

        Args:
            message: Human-readable fallback reason.
            reason: Structured fallback reason enum.
            include_rich_artifacts: Whether already extracted rich artifacts should
                be preserved in the fallback workbook.

        Returns:
            PipelineResult for the fallback run.
        """
        state.fallback_reason = reason
        log_fallback(logger, reason, message)
        logger.info("Fallback pipeline start: %s", reason.value)
        workbook = build_cells_tables_workbook(
            inputs=inputs,
            artifacts=artifacts,
            reason=message,
            include_rich_artifacts=include_rich_artifacts,
        )
        logger.info("Fallback pipeline completed.")
        return PipelineResult(workbook=workbook, artifacts=artifacts, state=state)

    if not plan.use_com:
        if inputs.mode == "light":
            return _run_light_pipeline(
                inputs=inputs,
                artifacts=artifacts,
                state=state,
                fallback=_fallback,
            )
        if inputs.mode == "libreoffice":
            result = _run_libreoffice_pipeline(
                inputs=inputs,
                artifacts=artifacts,
                state=state,
                fallback=_fallback,
            )
            return result
        return _fallback(
            "No COM-backed runtime is required for this mode.",
            FallbackReason.LIGHT_MODE,
        )

    if os.getenv("SKIP_COM_TESTS"):
        return _fallback(
            "SKIP_COM_TESTS is set; skipping COM/xlwings access.",
            FallbackReason.SKIP_COM_TESTS,
        )

    try:
        with xlwings_workbook(inputs.file_path) as workbook:
            state.com_attempted = True
            try:
                run_com_pipeline(plan.com_steps, inputs, artifacts, workbook)
                raw_sheets = collect_sheet_raw_data(
                    cell_data=artifacts.cell_data,
                    shape_data=artifacts.shape_data,
                    chart_data=artifacts.chart_data,
                    merged_cell_data=artifacts.merged_cell_data,
                    workbook=workbook,
                    mode=inputs.mode,
                    include_merged_values_in_rows=inputs.include_merged_values_in_rows,
                    print_area_data=artifacts.print_area_data
                    if inputs.include_print_areas
                    else None,
                    auto_page_break_data=artifacts.auto_page_break_data
                    if inputs.include_auto_page_breaks
                    else None,
                    formulas_map_data=artifacts.formulas_map_data,
                    colors_map_data=artifacts.colors_map_data,
                    openpyxl_session=session,
                )
                raw_workbook = WorkbookRawData(
                    book_name=inputs.file_path.name, sheets=raw_sheets
                )
                state.com_succeeded = True
                return PipelineResult(
                    workbook=build_workbook_data(raw_workbook),
                    artifacts=artifacts,
                    state=state,
                )
            except Exception as exc:
                return _fallback(
                    f"COM pipeline failed ({exc!r}).",
                    FallbackReason.COM_PIPELINE_FAILED,
                )
    except Exception as exc:
        return _fallback(
            f"xlwings/Excel COM is unavailable. ({exc!r})",
            FallbackReason.COM_UNAVAILABLE,
        )


def build_cells_tables_workbook(
    *,
    inputs: ExtractionInputs,
    artifacts: ExtractionArtifacts,
    reason: str,
    include_rich_artifacts: bool = False,
) -> WorkbookData:
    """
    Builds a WorkbookData from available cell rows and detected table candidates to use as a fallback when COM-based extraction is not used or has failed.

    Parameters:
        inputs (ExtractionInputs): Resolved extraction inputs that control which extra maps and merged-value handling to include.
        artifacts (ExtractionArtifacts): Collected artifacts produced by pre-COM extraction steps; cell rows and any existing maps are consumed from here.
        reason (str): Short description of why the fallback is being used (logged for debugging).

    Returns:
        WorkbookData: A workbook composed from the available per-sheet cell rows, detected table candidates, merged-cell information, and any resolved formulas and colors maps. When `include_rich_artifacts` is false, shapes and charts are empty. Formulas and colors maps are extracted from artifacts or from the Openpyxl backend when requested and not already present.
    """
    logger.info("Building fallback workbook: %s", reason)
    backend = OpenpyxlBackend(inputs.file_path, session=artifacts.openpyxl_session)
    colors_map_data = artifacts.colors_map_data
    if inputs.include_colors_map and colors_map_data is None:
        colors_map_data = backend.extract_colors_map(
            include_default_background=inputs.include_default_background,
            ignore_colors=inputs.ignore_colors,
        )
    formulas_map_data = artifacts.formulas_map_data
    if (
        inputs.include_formulas_map
        and formulas_map_data is None
        and not inputs.use_com_for_formulas
    ):
        formulas_map_data = backend.extract_formulas_map()
    sheets: dict[str, SheetRawData] = {}
    for sheet_name, rows in artifacts.cell_data.items():
        detect_start = time.monotonic()
        sheet_colors = (
            colors_map_data.get_sheet(sheet_name) if colors_map_data else None
        )
        sheet_formulas = (
            formulas_map_data.get_sheet(sheet_name) if formulas_map_data else None
        )
        tables = backend.detect_tables(sheet_name, mode=inputs.mode)
        logger.info(
            "detect_tables for %s completed in %.2fs",
            sheet_name,
            time.monotonic() - detect_start,
        )
        merged_cells = artifacts.merged_cell_data.get(sheet_name, [])
        filtered_rows = (
            rows
            if inputs.include_merged_values_in_rows
            else _filter_rows_excluding_merged_values(rows, merged_cells)
        )
        sheets[sheet_name] = SheetRawData(
            rows=filtered_rows,
            shapes=artifacts.shape_data.get(sheet_name, [])
            if include_rich_artifacts
            else [],
            charts=artifacts.chart_data.get(sheet_name, [])
            if include_rich_artifacts
            else [],
            table_candidates=tables,
            print_areas=artifacts.print_area_data.get(sheet_name, [])
            if inputs.include_print_areas
            else [],
            auto_print_areas=[],
            formulas_map=sheet_formulas.formulas_map if sheet_formulas else {},
            colors_map=sheet_colors.colors_map if sheet_colors else {},
            merged_cells=merged_cells,
        )
    raw = WorkbookRawData(book_name=inputs.file_path.name, sheets=sheets)
    return build_workbook_data(raw)


def _ooxml_legacy_surfaces() -> dict[str, object]:
    """Read the fixed compatibility surfaces while preserving runtime overrides."""
    return {
        "OpenpyxlExtractionSession": OpenpyxlExtractionSession,
        "OpenpyxlBackend": OpenpyxlBackend,
        "OoxmlRichBackend": OoxmlRichBackend,
        "build_pre_com_pipeline": build_pre_com_pipeline,
        "build_pipeline_plan": build_pipeline_plan,
        "run_pipeline": run_pipeline,
        "resolve_rich_backend": resolve_rich_backend,
        "step_extract_cells": step_extract_cells,
        "step_extract_print_areas_openpyxl": step_extract_print_areas_openpyxl,
        "step_extract_formulas_map_openpyxl": step_extract_formulas_map_openpyxl,
        "step_extract_colors_map_openpyxl": step_extract_colors_map_openpyxl,
        "step_extract_merged_cells_openpyxl": step_extract_merged_cells_openpyxl,
    }


_OOXML_LEGACY_SURFACES = _ooxml_legacy_surfaces()
_OPENPYXL_BACKEND_METHODS = {
    name: getattr(OpenpyxlBackend, name)
    for name in (
        "extract_cells",
        "extract_print_areas",
        "extract_formulas_map",
        "extract_colors_map",
        "extract_merged_cells",
        "detect_tables",
    )
}
_LEGACY_WORKBOOK_CALLS = [
    (module, name, getattr(module, name))
    for module, name in (
        (cell_helpers, "openpyxl_workbook"),
        (workbook_helpers, "openpyxl_workbook"),
        (workbook_helpers, "load_workbook"),
    )
]


def _ooxml_compatibility_reason(inputs: ExtractionInputs) -> str | None:
    """Retain opt-in color and legacy override behavior through compatibility."""
    if inputs.include_colors_map:
        return "colors_map is not supported by the direct OOXML backend"
    if any(
        unwrap(getattr(module, name)) is not unwrap(default)
        for module, name, default in _LEGACY_WORKBOOK_CALLS
    ):
        return "legacy workbook override requires the compatibility backend"
    current_surfaces = _ooxml_legacy_surfaces()
    if any(
        current_surfaces[name] is not default
        for name, default in _OOXML_LEGACY_SURFACES.items()
    ):
        return "legacy pipeline override requires the compatibility backend"
    if any(
        getattr(OpenpyxlBackend, name) is not default
        for name, default in _OPENPYXL_BACKEND_METHODS.items()
    ):
        return "legacy backend method override requires the compatibility backend"
    from . import cells
    from .backends import ooxml_backend, openpyxl_backend

    if (
        ooxml_backend.read_sheet_drawings
        is not ooxml_backend._DEFAULT_READ_SHEET_DRAWINGS
    ):
        return "legacy drawing reader override requires the compatibility backend"

    if any(
        getattr(openpyxl_backend, name) is not default
        or getattr(cells, name) is not default
        for name, default in openpyxl_backend._DEFAULT_HELPERS.items()
    ):
        return "legacy extraction helper override requires the compatibility backend"
    if (
        openpyxl_backend.openpyxl_workbook
        is not openpyxl_backend._DEFAULT_OPENPYXL_WORKBOOK
    ):
        return "legacy workbook override requires the compatibility backend"
    return None
