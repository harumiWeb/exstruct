"""Shared helpers for opt-in, source-aware cell extraction."""

from __future__ import annotations

from typing import Literal

CellValueMode = Literal["legacy", "typed"]
CellScalar = str | int | float | bool


def validate_cell_value_options(
    cell_value_mode: str, include_cell_formats: bool
) -> CellValueMode:
    """Validate the cell-value options and return the normalized mode."""
    if cell_value_mode not in {"legacy", "typed"}:
        raise ValueError("cell_value_mode must be 'legacy' or 'typed'")
    if include_cell_formats and cell_value_mode != "typed":
        raise ValueError("include_cell_formats requires cell_value_mode='typed'")
    return cell_value_mode  # type: ignore[return-value]


def cell_metadata(
    kind: Literal[
        "text", "number", "boolean", "date_serial", "iso_date", "error", "formula"
    ],
    *,
    error: str | None = None,
    cache_status: Literal["missing"] | None = None,
    number_format: str | None = None,
    date_system: Literal["1900", "1904"] | None = None,
) -> dict[str, str]:
    """Build the sparse metadata payload accepted by ``CellMetadata``."""
    metadata: dict[str, str] = {"kind": kind}
    if error is not None:
        metadata["error"] = error
    if cache_status is not None:
        metadata["cache_status"] = cache_status
    if number_format is not None:
        metadata["number_format"] = number_format
    if date_system is not None:
        metadata["date_system"] = date_system
    return metadata


def typed_value(value: object) -> str | int | float | bool:
    """Return a scalar unchanged, rejecting decoded objects that lose storage."""
    if isinstance(value, bool):
        return value
    if isinstance(value, (str, int, float)):
        return value
    raise ValueError(
        "Typed cell extraction cannot represent this decoded value without "
        "source storage evidence"
    )
