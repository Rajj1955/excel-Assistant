"""Literal and operator compatibility rules shared by planner and validator.

These rules describe what the AST means; they never rewrite a value. If a
literal is incompatible with a resolved column type, planning fails with a
typed reason instead of silently coercing it.
"""

from __future__ import annotations

import math
import re
from datetime import date, datetime
from typing import Final

from excel_assistant.planning.errors import planning_error
from excel_assistant.schemas.nlu import ComparisonOperator
from excel_assistant.schemas.planning import PlanRejectionReason
from excel_assistant.schemas.workbook import ColumnType

_ISO_DATE: Final[re.Pattern[str]] = re.compile(
    r"^\d{4}-\d{2}-\d{2}(?:[ T]\d{2}:\d{2}:\d{2}(?:\.\d+)?)?$"
)
_ORDERED_OPERATORS: Final[frozenset[ComparisonOperator]] = frozenset(
    {
        ComparisonOperator.GT,
        ComparisonOperator.GTE,
        ComparisonOperator.LT,
        ComparisonOperator.LTE,
        ComparisonOperator.BETWEEN,
    }
)
_COMPARABLE_TYPES: Final[frozenset[ColumnType]] = frozenset(
    {ColumnType.NUMERIC, ColumnType.DATE, ColumnType.TEXT, ColumnType.BOOLEAN}
)


def is_ordered_operator(operator: ComparisonOperator) -> bool:
    return operator in _ORDERED_OPERATORS


def comparable_column_type(column_type: ColumnType) -> bool:
    return column_type in _COMPARABLE_TYPES


def is_finite_number(value: object) -> bool:
    """Return true only for a real, finite number; booleans are not numbers.

    Oversized integers cannot be represented as finite IEEE doubles. They are
    reported as invalid literals by :func:`check_literal` through a typed
    ``PlanningError`` instead of leaking :class:`OverflowError` from ``float``.
    """

    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return False
    if isinstance(value, int):
        try:
            return math.isfinite(float(value))
        except OverflowError:
            return False
    return math.isfinite(value)


def parse_iso_date_literal(value: str) -> date | datetime | None:
    """Parse a strict ISO date/datetime literal, or return ``None`` if invalid.

    The regex guard keeps the accepted surface identical to the plan contract;
    ``fromisoformat`` then verifies the calendar date and clock time.
    """

    text = value.strip()
    if _ISO_DATE.fullmatch(text) is None:
        return None
    try:
        if "T" in text or " " in text:
            return datetime.fromisoformat(text)
        return date.fromisoformat(text)
    except ValueError:
        return None


def check_literal(
    value: object,
    column_type: ColumnType,
    *,
    field_name: str,
    operator: ComparisonOperator,
) -> None:
    """Reject an incompatible literal without attempting any coercion."""

    valid = False
    if column_type is ColumnType.NUMERIC:
        valid = is_finite_number(value)
    elif column_type is ColumnType.TEXT:
        valid = isinstance(value, str) and bool(value.strip())
    elif column_type is ColumnType.DATE:
        valid = isinstance(value, str) and parse_iso_date_literal(value) is not None
    elif column_type is ColumnType.BOOLEAN:
        valid = isinstance(value, bool)

    if not valid:
        raise planning_error(
            PlanRejectionReason.INVALID_VALUE,
            f"value {value!r} is not valid for a {column_type.value} field",
            field=field_name,
            operator=operator.value,
            column_type=column_type.value,
            value=repr(value),
        )


def check_operator(
    operator: ComparisonOperator,
    column_type: ColumnType,
    *,
    field_name: str,
) -> None:
    """Reject operators that have no defined meaning for a column type."""

    if not comparable_column_type(column_type):
        raise planning_error(
            PlanRejectionReason.INVALID_FIELD_TYPE,
            f"field {field_name!r} has type {column_type.value}, which cannot "
            "be used in a Phase 1 condition",
            field=field_name,
            column_type=column_type.value,
        )
    if is_ordered_operator(operator) and column_type not in (
        ColumnType.NUMERIC,
        ColumnType.DATE,
    ):
        raise planning_error(
            PlanRejectionReason.INVALID_OPERATOR,
            f"operator {operator.value!r} is not supported for "
            f"{column_type.value} field {field_name!r}",
            field=field_name,
            operator=operator.value,
            column_type=column_type.value,
        )


def iso_date_text(value: date | datetime) -> str:
    """Render an already-typed date literal for comparison with DATE columns."""

    return value.isoformat()


__all__ = [
    "check_literal",
    "check_operator",
    "comparable_column_type",
    "is_finite_number",
    "is_ordered_operator",
    "parse_iso_date_literal",
]
