"""Header-row resolution for single-row, multi-row and merged headers."""

from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass
from typing import Final

from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from excel_assistant.enums import Severity
from excel_assistant.schemas.workbook import HeaderMode, SchemaWarning
from excel_assistant.workbook.normalization import (
    cell_text,
    display_header_path,
    normalize_header_path,
)

_NO_VALUE: Final[str] = ""


@dataclass(frozen=True)
class HeaderCellResolution:
    """One header-grid cell after merge fill-forward has been applied."""

    value: str = _NO_VALUE
    is_merged: bool = False
    fill_forward_applied: bool = False
    uncached_formula: bool = False


@dataclass(frozen=True)
class HeaderResolution:
    """The full header grid for one worksheet plus structural warnings."""

    cells: dict[tuple[int, int], HeaderCellResolution]
    rows: tuple[int, ...]
    warnings: tuple[SchemaWarning, ...]

    def value(self, row: int, column: int) -> str:
        cell = self.cells.get((row, column))
        return cell.value if cell is not None else _NO_VALUE

    def column_values(self, column: int) -> tuple[str, ...]:
        return tuple(self.value(row, column) for row in self.rows)

    def is_merged(self, column: int) -> bool:
        return any(
            self.cells.get((row, column), HeaderCellResolution()).is_merged
            for row in self.rows
        )

    def fill_forward_applied(self, column: int) -> bool:
        return any(
            self.cells.get(
                (row, column), HeaderCellResolution()
            ).fill_forward_applied
            for row in self.rows
        )

    def column_fill_forward_flags(self, column: int) -> tuple[bool, ...]:
        """Per-header-row fill-forward evidence for one column."""

        return tuple(
            self.cells.get(
                (row, column), HeaderCellResolution()
            ).fill_forward_applied
            for row in self.rows
        )

    def uncached_formula_cells(self) -> tuple[tuple[int, int], ...]:
        return tuple(
            sorted(
                coordinate
                for coordinate, cell in self.cells.items()
                if cell.uncached_formula
            )
        )


def _read_header_cell(
    worksheet: Worksheet,
    value_worksheet: Worksheet,
    row: int,
    column: int,
) -> HeaderCellResolution:
    cell = worksheet.cell(row=row, column=column)
    if cell.data_type == "f":
        cached = value_worksheet.cell(row=row, column=column).value
        if cached is None:
            return HeaderCellResolution(uncached_formula=True)
        return HeaderCellResolution(value=cell_text(cached))
    return HeaderCellResolution(value=cell_text(cell.value))


def resolve_header_cells(
    worksheet: Worksheet,
    value_worksheet: Worksheet,
    *,
    sheet_name: str,
    start_row: int,
    row_count: int,
    max_row: int,
    max_column: int,
    fill_forward_merged: bool,
) -> HeaderResolution:
    """Read the configured header rows, applying merged-cell geometry.

    Excel stores a merged value only in the top-left anchor cell. When
    ``fill_forward_merged`` is true (the default), every cell in the header
    intersection receives that anchor value and records that fill-forward was
    applied. When it is false, only the anchor keeps the value and a structured
    warning explains the consequence.
    """

    rows = tuple(range(start_row, start_row + row_count))
    last_header_row = rows[-1]
    cells: dict[tuple[int, int], HeaderCellResolution] = {}
    warnings: list[SchemaWarning] = []
    warned_merge_ranges: set[str] = set()

    for merged in worksheet.merged_cells.ranges:
        intersect_min_row = max(merged.min_row, start_row)
        intersect_max_row = min(merged.max_row, last_header_row)
        intersect_min_col = merged.min_col
        intersect_max_col = min(merged.max_col, max_column)
        if intersect_min_row > intersect_max_row:
            continue
        if intersect_min_col > intersect_max_col:
            continue

        anchor = _read_header_cell(
            worksheet,
            value_worksheet,
            merged.min_row,
            merged.min_col,
        )
        range_text = str(merged)
        span = (
            (intersect_max_row - intersect_min_row + 1)
            * (intersect_max_col - intersect_min_col + 1)
        )

        if not fill_forward_merged:
            anchor_in_header = (
                start_row <= merged.min_row <= last_header_row
                and merged.min_col <= max_column
            )
            if span > 1 or not anchor_in_header:
                if range_text not in warned_merge_ranges:
                    warned_merge_ranges.add(range_text)
                    if span > 1:
                        message = (
                            f"Merged header range {range_text} spans multiple "
                            "cells but fill_forward_merged is disabled; "
                            "spanned header cells remain empty."
                        )
                    else:
                        message = (
                            f"Merged header range {range_text} has its anchor "
                            "outside the configured header rows and "
                            "fill_forward_merged is disabled; the intersecting "
                            "header cell remains empty."
                        )
                    warnings.append(
                        SchemaWarning(
                            code="merged-header-fill-disabled",
                            message=message,
                            severity=Severity.WARNING,
                            sheet=sheet_name,
                            column=get_column_letter(merged.min_col),
                        )
                    )

        if merged.max_row > last_header_row:
            warnings.append(
                SchemaWarning(
                    code="merged-header-extends-into-data",
                    message=(
                        f"Merged range {range_text} intersects the header rows "
                        "and extends into the data region."
                    ),
                    severity=Severity.INFO,
                    sheet=sheet_name,
                    column=get_column_letter(merged.min_col),
                )
            )

        for row in range(intersect_min_row, intersect_max_row + 1):
            if row > max_row:
                continue
            for column in range(intersect_min_col, intersect_max_col + 1):
                is_anchor = row == merged.min_row and column == merged.min_col
                if fill_forward_merged or is_anchor:
                    value = anchor.value
                    uncached = anchor.uncached_formula
                else:
                    value = _NO_VALUE
                    uncached = False
                cells[(row, column)] = HeaderCellResolution(
                    value=value,
                    is_merged=True,
                    fill_forward_applied=bool(value) and not is_anchor,
                    uncached_formula=uncached,
                )

    for row in rows:
        if row > max_row:
            continue
        for column in range(1, max_column + 1):
            if (row, column) in cells:
                continue
            cells[(row, column)] = _read_header_cell(
                worksheet,
                value_worksheet,
                row,
                column,
            )

    warnings.sort(key=lambda warning: (warning.code, warning.column or ""))
    return HeaderResolution(cells=cells, rows=rows, warnings=tuple(warnings))


def _dedupe_fill_forward(
    levels: Sequence[tuple[str, bool]],
    *,
    use_flags: bool,
) -> list[str]:
    deduped: list[str] = []
    for value, filled_forward in levels:
        if (
            deduped
            and deduped[-1].casefold() == value.casefold()
            and (filled_forward or not use_flags)
        ):
            continue
        deduped.append(value)
    return deduped


def assemble_header_path(
    values: Sequence[str],
    mode: HeaderMode,
    *,
    fill_forward_flags: Sequence[bool] | None = None,
) -> tuple[str, ...]:
    """Turn the per-row header values for one column into a path.

    * ``single`` keeps the one header line.
    * ``multi_row_flat`` joins the non-empty lines with a space.
    * ``multi_row_hierarchical`` preserves each distinct parent/child level.

    When ``fill_forward_flags`` is supplied, a repeated value is collapsed only
    when that row's cell was produced by merged-cell fill-forward. A genuine
    repeated level (for example two separate header rows that both say
    ``"Sales"``) is preserved. Without flags, consecutive duplicates are
    collapsed for backward compatibility with hand-built paths.
    """

    if fill_forward_flags is not None and len(fill_forward_flags) != len(values):
        raise ValueError(
            "fill_forward_flags must align with values: "
            f"{len(fill_forward_flags)} flags for {len(values)} values"
        )
    levels = [
        (value.strip(), filled_forward)
        for value, filled_forward in zip(
            values,
            fill_forward_flags
            if fill_forward_flags is not None
            else (False,) * len(values),
            strict=True,
        )
        if value.strip()
    ]
    if not levels:
        return ()
    if mode is HeaderMode.SINGLE:
        return (levels[0][0],)
    deduped = _dedupe_fill_forward(
        levels,
        use_flags=fill_forward_flags is not None,
    )
    if mode is HeaderMode.MULTI_ROW_FLAT:
        return (" ".join(deduped),)
    return tuple(deduped)


def header_texts(path: Sequence[str]) -> tuple[str, str]:
    """Return ``(original, normalized)`` display strings for a header path."""

    return display_header_path(path), normalize_header_path(path)
