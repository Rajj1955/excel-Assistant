"""Shared A1 parsing and Excel grid-bound validation.

Validation uses this module to reject malformed, noncanonical, or out-of-grid
references without mutating plan nodes.
"""

from __future__ import annotations

import re

from excel_assistant.planning.errors import planning_error
from excel_assistant.schemas.planning import PlanRejectionReason

EXCEL_MAX_ROW = 1_048_576
EXCEL_MAX_COL = 16_384  # XFD
EXCEL_MAX_COL_LETTERS = "XFD"

_CELL_RE = re.compile(r"^([A-Za-z]{1,3})([1-9][0-9]{0,6})$")
_RANGE_RE = re.compile(
    r"^([A-Za-z]{1,3})([1-9][0-9]{0,6}):([A-Za-z]{1,3})([1-9][0-9]{0,6})$"
)


def _col_to_index(letters: str) -> int:
    value = 0
    for char in letters.upper():
        if not ("A" <= char <= "Z"):
            raise ValueError("invalid column")
        value = value * 26 + (ord(char) - ord("A") + 1)
    return value


def _reject(node_id: str, value: str, message: str) -> Exception:
    return planning_error(
        PlanRejectionReason.INVALID_PLAN,
        message,
        node=node_id,
        target=value,
    )


def parse_a1_cell(value: str, *, node_id: str, allow_dollar: bool = False) -> str:
    """Parse and validate a single A1 cell reference.

    Returns the canonical uppercase form (e.g. ``B2``). Noncanonical forms with
    ``$`` are rejected unless ``allow_dollar`` is explicitly True.
    """

    if not isinstance(value, str):
        raise _reject(node_id, str(value), f"node {node_id!r} target is not a string")
    raw = value.strip()
    if not raw:
        raise _reject(node_id, value, f"node {node_id!r} has an empty A1 reference")
    if "$" in raw and not allow_dollar:
        raise _reject(
            node_id,
            value,
            f"node {node_id!r} target {value!r} is not a canonical A1 cell reference",
        )
    match = _CELL_RE.fullmatch(raw.replace("$", ""))
    if match is None:
        raise _reject(
            node_id,
            value,
            f"node {node_id!r} target {value!r} is not an A1 cell reference",
        )
    col_letters = match.group(1).upper()
    row = int(match.group(2))
    col_index = _col_to_index(col_letters)
    if col_index > EXCEL_MAX_COL or row > EXCEL_MAX_ROW:
        raise _reject(
            node_id,
            value,
            f"node {node_id!r} A1 target {value!r} is outside the Excel grid "
            f"(max {EXCEL_MAX_COL_LETTERS}{EXCEL_MAX_ROW})",
        )
    return f"{col_letters}{row}"


def parse_a1_range(value: str, *, node_id: str) -> str:
    """Parse and validate an A1 cell or rectangular range.

    Accepts canonical ``A1`` or ``A1:B2`` forms. Rejects ``$``, arbitrary
    strings, and coordinates outside Excel bounds.
    """

    if not isinstance(value, str):
        raise _reject(node_id, str(value), f"node {node_id!r} range is not a string")
    raw = value.strip()
    if not raw:
        raise _reject(node_id, value, f"node {node_id!r} has an empty cell range")
    if "$" in raw:
        raise _reject(
            node_id,
            value,
            f"node {node_id!r} cell_range {value!r} is not a canonical A1 range",
        )
    if ":" in raw:
        match = _RANGE_RE.fullmatch(raw)
        if match is None:
            raise _reject(
                node_id,
                value,
                f"node {node_id!r} cell_range {value!r} is not a valid A1 range",
            )
        start = parse_a1_cell(f"{match.group(1)}{match.group(2)}", node_id=node_id)
        end = parse_a1_cell(f"{match.group(3)}{match.group(4)}", node_id=node_id)
        start_match = _CELL_RE.fullmatch(start)
        end_match = _CELL_RE.fullmatch(end)
        if start_match is None or end_match is None:  # pragma: no cover
            raise _reject(
                node_id,
                value,
                f"node {node_id!r} cell_range {value!r} is not a valid A1 range",
            )
        if (
            _col_to_index(end_match.group(1)) < _col_to_index(start_match.group(1))
            or int(end_match.group(2)) < int(start_match.group(2))
        ):
            raise _reject(
                node_id,
                value,
                f"node {node_id!r} A1 cell_range {value!r} has inverted bounds",
            )
        return f"{start}:{end}"
    return parse_a1_cell(raw, node_id=node_id)


__all__ = [
    "EXCEL_MAX_COL",
    "EXCEL_MAX_COL_LETTERS",
    "EXCEL_MAX_ROW",
    "parse_a1_cell",
    "parse_a1_range",
]
