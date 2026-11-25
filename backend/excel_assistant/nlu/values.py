"""Conservative scalar and list parsing for NLU evidence.

Nothing here tries to guess a workbook's unit convention. A percentage is kept
as the number the user wrote (``"10%"`` -> ``10``) and an ambiguous numeric
date is not converted at all. The planner is responsible for interpreting a
value against the resolved column's type and format.
"""

from __future__ import annotations

import re
from datetime import date, datetime
from typing import Final

from excel_assistant.schemas.nlu import ScalarLiteral

_NUMBER_PATTERN: Final[re.Pattern[str]] = re.compile(
    r"""
    ^\s*
    (?P<sign>[+-])?
    \s*(?P<currency>[$€£])?
    \s*
    (?P<number>
        \d{1,3}(?:,\d{3})+(?:\.\d+)?
        |\d+(?:\.\d+)?
        |\.\d+
    )
    \s*
    (?P<suffix>k|m|b|bn|thousand|million|billion)?
    \s*
    (?P<percent>%|percent|per\s+cent)?
    \s*$
    """,
    re.IGNORECASE | re.VERBOSE,
)

_ISO_DATE_PATTERN: Final[re.Pattern[str]] = re.compile(
    r"^\d{4}-\d{2}-\d{2}$"
)

#: Bounded English cardinal vocabulary used only for explicit row counts. It is
#: deliberately small and deterministic: NLU never infers a count from context.
_NUMBER_WORDS: Final[dict[str, int]] = {
    "zero": 0,
    "one": 1,
    "two": 2,
    "three": 3,
    "four": 4,
    "five": 5,
    "six": 6,
    "seven": 7,
    "eight": 8,
    "nine": 9,
    "ten": 10,
    "eleven": 11,
    "twelve": 12,
    "thirteen": 13,
    "fourteen": 14,
    "fifteen": 15,
    "sixteen": 16,
    "seventeen": 17,
    "eighteen": 18,
    "nineteen": 19,
    "twenty": 20,
}

COUNT_TOKEN_SOURCE: Final[str] = r"(?:\d+|" + "|".join(_NUMBER_WORDS) + r")"

_QUOTED_PATTERN: Final[re.Pattern[str]] = re.compile(
    r'^(?P<quote>"|\')(?P<body>.*)(?P=quote)$'
)

_MULTIPLIERS: Final[dict[str, float]] = {
    "k": 1_000.0,
    "thousand": 1_000.0,
    "m": 1_000_000.0,
    "million": 1_000_000.0,
    "b": 1_000_000_000.0,
    "bn": 1_000_000_000.0,
    "billion": 1_000_000_000.0,
}


def strip_value_punctuation(text: str) -> str:
    """Trim whitespace and sentence punctuation without touching operators."""

    return text.strip().strip(" \t\r\n,;:.!?\"'")


def unquote(text: str) -> str | None:
    """Return the body of a fully quoted string, or ``None``."""

    match = _QUOTED_PATTERN.match(text.strip())
    return match.group("body") if match else None


def parse_number(text: str) -> int | float | None:
    """Parse a numeric literal with common business suffixes.

    Supported forms include ``50000``, ``50,000``, ``$1,250.50``, ``50k``,
    ``1.5 million`` and ``10 percent``. Percentages are not divided by 100
    because the workbook's storage convention is unknown at NLU time.
    """

    match = _NUMBER_PATTERN.match(text)
    if match is None:
        return None

    number = float(match.group("number").replace(",", ""))
    if match.group("sign") == "-":
        number = -number
    suffix = (match.group("suffix") or "").lower()
    if suffix:
        number *= _MULTIPLIERS[suffix]

    if number.is_integer():
        return int(number)
    return number


def parse_count(text: str) -> int | None:
    """Parse an explicit digit or bounded English cardinal row count."""

    candidate = text.strip().casefold()
    number = parse_number(candidate)
    if isinstance(number, int) and number >= 0:
        return number
    if candidate in _NUMBER_WORDS:
        return _NUMBER_WORDS[candidate]
    return None


def parse_iso_date(text: str) -> str | None:
    """Return an ISO date string only when the input is unambiguous."""

    candidate = text.strip()
    if not _ISO_DATE_PATTERN.match(candidate):
        return None
    try:
        return date.fromisoformat(candidate).isoformat()
    except ValueError:
        return None


def parse_scalar(text: str, *, preserve_text_case: bool = True) -> ScalarLiteral:
    """Parse one literal value, preserving text when it is not numeric/date."""

    stripped = text.strip()
    quoted = unquote(stripped)
    if quoted is not None:
        return quoted

    candidate = strip_value_punctuation(stripped)
    if not candidate:
        return ""

    number = parse_number(candidate)
    if number is not None:
        return number

    iso_date = parse_iso_date(candidate)
    if iso_date is not None:
        return iso_date

    folded = candidate.casefold()
    if folded in {"true", "yes"}:
        return True
    if folded == "false":
        return False
    return candidate if preserve_text_case else folded


def split_value_list(text: str) -> tuple[str, ...]:
    """Split a membership list on commas, ``or``, ``and`` and ``nor``.

    The caller is responsible for stopping the list before a following
    predicate; see :func:`looks_like_predicate`.
    """

    parts = re.split(r"\s*(?:,|\bor\b|\band\b|\bnor\b)\s*", text.strip())
    return tuple(part for part in (part.strip() for part in parts) if part)


_PREDICATE_HINT: Final[re.Pattern[str]] = re.compile(
    r"\b(?:is|are|was|were|equals?|==|!=|<>|>=|<=|>|<|"
    r"greater\s+than|less\s+than|more\s+than|fewer\s+than|"
    r"over|under|above|below|between|in|not\s+in)\b",
    re.IGNORECASE,
)


def looks_like_predicate(text: str) -> bool:
    """Heuristic used only to stop a membership list before a new predicate."""

    return bool(_PREDICATE_HINT.search(text))


def scalar_display(value: ScalarLiteral) -> str:
    """Stable display form used in reasons and diagnostics."""

    if value is None:
        return "none"
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, (int, float)):
        return str(value)
    return str(value)


def coerce_datetime(value: object) -> date | datetime | None:
    """Small helper for callers that want date-like scalar values."""

    if isinstance(value, (date, datetime)):
        return value
    return None
