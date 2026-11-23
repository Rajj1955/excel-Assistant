"""Workbook intelligence: safe loading, header resolution and schema extraction."""

from __future__ import annotations

from excel_assistant.workbook.extraction import (
    DEFAULT_SAMPLE_LIMIT,
    extract_sheet_schema,
    extract_workbook_schema,
    load_workbook_schema,
)
from excel_assistant.workbook.headers import (
    HeaderCellResolution,
    HeaderResolution,
    assemble_header_path,
    header_texts,
    resolve_header_cells,
)
from excel_assistant.workbook.normalization import (
    canonical_header_key,
    cell_text,
    collapse_whitespace,
    display_header_path,
    normalize_header,
    normalize_header_path,
)
from excel_assistant.workbook.source import WorkbookSource, open_workbook_source

__all__ = [
    "DEFAULT_SAMPLE_LIMIT",
    "HeaderCellResolution",
    "HeaderResolution",
    "WorkbookSource",
    "assemble_header_path",
    "canonical_header_key",
    "cell_text",
    "collapse_whitespace",
    "display_header_path",
    "extract_sheet_schema",
    "extract_workbook_schema",
    "header_texts",
    "load_workbook_schema",
    "normalize_header",
    "normalize_header_path",
    "open_workbook_source",
    "resolve_header_cells",
]
