"""Cross-cutting enumerations shared by configuration and contracts."""

from __future__ import annotations

from enum import StrEnum


class Severity(StrEnum):
    """Severity of a diagnostic attached to a schema or report."""

    INFO = "info"
    WARNING = "warning"
    ERROR = "error"


class Decision(StrEnum):
    """Outcome of confidence orchestration."""

    PROCEED = "proceed"
    CLARIFY = "clarify"
    REJECT = "reject"


class WritePolicy(StrEnum):
    """How an execution writes its results back to disk."""

    COPY_ONLY = "copy_only"
    IN_PLACE_WITH_BACKUP = "in_place_with_backup"
    IN_PLACE = "in_place"


class OutputCollisionPolicy(StrEnum):
    """How a copy-only write treats an existing destination workbook."""

    BACKUP = "backup"
    REJECT = "reject"


class FormulaCompatibility(StrEnum):
    """Target Excel function set for generated formulas."""

    MODERN = "modern"
    LEGACY = "legacy"


class OutputMode(StrEnum):
    """How a pivot-style operation emits its result."""

    SUMMARY_TABLE = "summary_table"
    RECIPE_ONLY = "recipe_only"


class EngineTag(StrEnum):
    """Provenance tag for computed values."""

    PANDAS_INDEPENDENT = "pandas-independent"


class RecalcState(StrEnum):
    """State of Excel-side recalculation for a written formula."""

    PENDING = "pending"
