"""Workbook metadata contracts.

The contracts deliberately support multi-row, merged, empty and duplicate
header cells from the outset. Step 2 implements extraction; Step 1 only fixes
the shape so later header reconstruction cannot require breaking changes.
"""

from __future__ import annotations

from collections.abc import Iterator
from datetime import datetime, timezone
from enum import StrEnum
from typing import Any

from pydantic import BaseModel, ConfigDict, Field, computed_field, model_validator

from excel_assistant.enums import Severity
from excel_assistant.normalization import canonical_header_key, normalize_header

ScalarSample = str | int | float | bool | None

#: Highest addressable worksheet row in the XLSX format. Header ranges are
#: validated against this bound so a malformed configuration cannot point
#: outside the worksheet grid.
EXCEL_MAX_ROW = 1_048_576


class ColumnType(StrEnum):
    NUMERIC = "numeric"
    TEXT = "text"
    DATE = "date"
    BOOLEAN = "boolean"
    EMPTY = "empty"
    UNKNOWN = "unknown"


class HeaderMode(StrEnum):
    SINGLE = "single"
    MULTI_ROW_FLAT = "multi_row_flat"
    MULTI_ROW_HIERARCHICAL = "multi_row_hierarchical"


class HeaderConfig(BaseModel):
    """Header layout for one sheet.

    ``start_row`` is a **1-based worksheet row**, matching Excel and
    ``openpyxl``, so the first row of a sheet is ``1``. ``row_count == 1``
    means a classic single header row. Multi-row modes require at least two
    rows: ``multi_row_flat`` concatenates the cells, while
    ``multi_row_hierarchical`` preserves the parent -> child path in order.

    The complete range ``start_row .. start_row + row_count - 1`` must fit
    inside Excel's worksheet grid.
    """

    model_config = ConfigDict(frozen=True)

    start_row: int = Field(default=1, ge=1, le=EXCEL_MAX_ROW)
    row_count: int = Field(default=1, ge=1, le=20)
    mode: HeaderMode = HeaderMode.SINGLE
    fill_forward_merged: bool = True

    @model_validator(mode="after")
    def _check_mode(self) -> "HeaderConfig":
        if self.row_count == 1 and self.mode is not HeaderMode.SINGLE:
            raise ValueError("row_count=1 requires mode='single'")
        if self.row_count > 1 and self.mode is HeaderMode.SINGLE:
            raise ValueError("row_count>1 requires a multi-row mode")
        end_row = self.start_row + self.row_count - 1
        if end_row > EXCEL_MAX_ROW:
            raise ValueError(
                "header range ends outside the worksheet grid: "
                f"start_row={self.start_row}, row_count={self.row_count}, "
                f"end_row={end_row}, max_row={EXCEL_MAX_ROW}"
            )
        return self


class SchemaWarning(BaseModel):
    """Structured diagnostic produced while understanding a workbook."""

    model_config = ConfigDict(frozen=True)

    code: str = Field(min_length=1)
    message: str = Field(min_length=1)
    severity: Severity = Severity.WARNING
    sheet: str | None = None
    column: str | None = None


class ColumnMeta(BaseModel):
    """One addressable column inside a sheet.

    ``key`` is the workbook-stable identity (``"<sheet>!<letter>"``); the
    display name is never used as identity because duplicate headers are legal
    in plain ranges.
    """

    model_config = ConfigDict(frozen=True)

    key: str = Field(
        min_length=1,
        description="Structural identity: '<sheet>!<column letter>'.",
    )
    sheet: str = Field(min_length=1)
    column_letter: str = Field(min_length=1)
    index: int = Field(ge=0, description="0-based column index.")
    header_path: tuple[str, ...] = ()
    header_original: str = ""
    header_normalized: str = ""
    data_type: ColumnType = ColumnType.UNKNOWN
    is_merged: bool = Field(
        default=False,
        description="True when the column participates in a merged header range.",
    )
    is_empty_header: bool = False
    fill_forward_applied: bool = Field(
        default=False,
        description="True when a merged header value was propagated into this column.",
    )
    samples: tuple[ScalarSample, ...] = ()

    @computed_field  # type: ignore[prop-decorator]
    @property
    def header_key(self) -> str:
        """Alias-independent key derived from the header path.

        This is a *display/diagnostic* key, never a column identity. It is
        computed from normalized path levels so it cannot drift from
        ``header_path``. When only the normalized display string is available,
        the same canonicalization is applied to it.
        """

        parts = [normalize_header(part) for part in self.header_path]
        parts = [part for part in parts if part]
        if parts:
            return "|".join(parts)
        if self.header_normalized.strip():
            normalized = canonical_header_key(self.header_normalized)
            if normalized:
                return normalized
        return f"_{self.column_letter.lower()}"

    @computed_field  # type: ignore[prop-decorator]
    @property
    def qualified_name(self) -> str:
        """Human-readable ``Sheet.Header`` reference used in messages."""

        if self.header_original:
            return f"{self.sheet}.{self.header_original}"
        return f"{self.sheet}!{self.column_letter}"


class SheetMeta(BaseModel):
    """One worksheet and its columns."""

    model_config = ConfigDict(frozen=True)

    name: str = Field(min_length=1)
    index: int = Field(ge=0)
    header_config: HeaderConfig = Field(default_factory=HeaderConfig)
    columns: tuple[ColumnMeta, ...] = ()
    row_count: int = Field(
        default=0,
        ge=0,
        description=(
            "Data rows from the row after the header range through the last "
            "non-empty row, including interior blank rows."
        ),
    )
    column_count: int = Field(
        default=0,
        ge=0,
        description="Number of addressable columns; blank separator columns are skipped.",
    )
    warnings: tuple[SchemaWarning, ...] = ()
    is_reliable: bool = True

    def column_by_letter(self, letter: str) -> ColumnMeta | None:
        wanted = letter.strip().upper()
        for column in self.columns:
            if column.column_letter.upper() == wanted:
                return column
        return None

    def columns_by_normalized(self, name: str) -> tuple[ColumnMeta, ...]:
        """Return all columns whose canonical header key matches ``name``."""

        wanted = canonical_header_key(name)
        return tuple(c for c in self.columns if c.header_key == wanted)


class WorkbookSchema(BaseModel):
    """Workbook-wide schema, including reliability diagnostics."""

    model_config = ConfigDict(frozen=True)

    schema_version: int = 1
    workbook_id: str = Field(min_length=1)
    #: Stable hash of the source file bytes, computed during extraction and
    #: used as part of the header-embedding cache key.
    workbook_hash: str | None = Field(
        default=None,
        description="SHA-256 hex digest of the source file bytes.",
    )
    path: str = Field(min_length=1)
    sheets: tuple[SheetMeta, ...] = ()
    #: Workbook-level default; each worksheet may override it.
    header_config: HeaderConfig = Field(default_factory=HeaderConfig)
    schema_warnings: tuple[SchemaWarning, ...] = ()
    is_reliable: bool = True
    created_at: datetime = Field(
        default_factory=lambda: datetime.now(timezone.utc)
    )

    @model_validator(mode="after")
    def _check_uniqueness(self) -> "WorkbookSchema":
        sheet_names = [sheet.name for sheet in self.sheets]
        if len(sheet_names) != len(set(sheet_names)):
            raise ValueError("sheet names must be unique within a workbook")
        keys: list[str] = []
        for sheet in self.sheets:
            for column in sheet.columns:
                if not column.key.startswith(f"{sheet.name}!"):
                    raise ValueError(
                        f"column key {column.key!r} does not belong to sheet {sheet.name!r}"
                    )
                keys.append(column.key)
        if len(keys) != len(set(keys)):
            raise ValueError("column keys must be unique within a workbook")
        if self.is_reliable and any(not sheet.is_reliable for sheet in self.sheets):
            raise ValueError(
                "workbook cannot be reliable while a worksheet is unreliable"
            )
        return self

    def sheet(self, name: str) -> SheetMeta | None:
        wanted = name.strip().lower()
        for sheet in self.sheets:
            if sheet.name.lower() == wanted:
                return sheet
        return None

    def iter_columns(self) -> Iterator[ColumnMeta]:
        for sheet in self.sheets:
            yield from sheet.columns

    def column_by_key(self, key: str) -> ColumnMeta | None:
        for column in self.iter_columns():
            if column.key == key:
                return column
        return None

    def columns_by_header_key(self, header_key: str) -> tuple[ColumnMeta, ...]:
        """Return *all* candidates with a matching header key.

        Deliberately plural: the resolver must never take the first textual
        match. An empty result means "not found"; more than one result is an
        ambiguity requiring clarification unless another signal disambiguates.
        """

        wanted = canonical_header_key(header_key)
        return tuple(c for c in self.iter_columns() if c.header_key == wanted)

    def identity(self, column: ColumnMeta) -> str:
        """Fully-qualified identity: workbook + worksheet + column."""

        return f"{self.workbook_id}:{column.key}"

    def as_debug_dict(self) -> dict[str, Any]:
        """Compact representation for logs and doctor output."""

        return {
            "workbook_id": self.workbook_id,
            "path": self.path,
            "is_reliable": self.is_reliable,
            "sheets": [
                {
                    "name": sheet.name,
                    "columns": [
                        {
                            "key": column.key,
                            "header": column.header_original,
                            "type": column.data_type.value,
                        }
                        for column in sheet.columns
                    ],
                }
                for sheet in self.sheets
            ],
            "warnings": [warning.model_dump(mode="json") for warning in self.schema_warnings],
        }
