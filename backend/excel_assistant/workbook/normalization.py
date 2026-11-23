"""Backward-compatible re-exports for workbook text helpers.

The implementation lives in :mod:`excel_assistant.normalization` so schema
contracts can derive the same header key without importing the workbook
package. This module keeps the established import path stable.
"""

from __future__ import annotations

from excel_assistant.normalization import (
    canonical_header_key,
    cell_text,
    collapse_whitespace,
    display_header_path,
    normalize_header,
    normalize_header_path,
)

__all__ = [
    "canonical_header_key",
    "cell_text",
    "collapse_whitespace",
    "display_header_path",
    "normalize_header",
    "normalize_header_path",
]
