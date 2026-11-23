"""Shared text normalization for headers and diagnostics.

Normalization is intentionally lossy and deterministic: it is a matching aid,
never an identity. Original worksheet text is always preserved elsewhere for
display and formula references. The helpers live outside the ``workbook``
package so both the schema contracts and the extractor can use them without a
circular import.
"""

from __future__ import annotations

import math
import re
import unicodedata
from collections.abc import Sequence
from datetime import date, datetime, time
from decimal import Decimal
from typing import Final

_WHITESPACE = re.compile(r"\s+", re.UNICODE)
_SEPARATORS = re.compile(r"[_\-/\\]+", re.UNICODE)
_PUNCTUATION = re.compile(r"[^\w\s]+", re.UNICODE)
_HEADER_PATH_SEPARATOR: Final[str] = " | "
_HEADER_KEY_SEPARATOR: Final[str] = "|"


def collapse_whitespace(text: str) -> str:
    """Trim and collapse runs of whitespace, including non-breaking spaces."""

    return _WHITESPACE.sub(" ", text.replace("\u00a0", " ")).strip()


def cell_text(value: object) -> str:
    """Render a worksheet cell as display text for a header or diagnostic.

    Dates use ISO form, booleans use Excel's ``TRUE``/``FALSE`` spelling, and
    integral floats lose their trailing ``.0`` so a year stored as ``2024.0``
    becomes ``"2024"``.
    """

    if value is None:
        return ""
    if isinstance(value, str):
        return collapse_whitespace(value)
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, datetime):
        return value.isoformat(sep=" ")
    if isinstance(value, (date, time)):
        return value.isoformat()
    if isinstance(value, Decimal):
        value = float(value)
    if isinstance(value, float):
        if not math.isfinite(value):
            return str(value)
        if value.is_integer():
            return str(int(value))
        return format(value, ".15g")
    if isinstance(value, int):
        return str(value)
    return collapse_whitespace(str(value))


def normalize_header(text: str) -> str:
    """Canonical, alias-independent comparison form of a header.

    The transformation is deliberately conservative: Unicode NFKC, casefold,
    separators to spaces, punctuation removed, whitespace collapsed. It never
    removes words, so a header such as ``"No. of Items"`` keeps ``"no"``.
    """

    normalized = unicodedata.normalize("NFKC", text).replace("\u00a0", " ")
    normalized = normalized.casefold()
    normalized = _SEPARATORS.sub(" ", normalized)
    normalized = _PUNCTUATION.sub(" ", normalized)
    return " ".join(normalized.split())


def normalize_header_path(parts: Sequence[str]) -> str:
    """Join normalized path components without losing their hierarchy."""

    normalized = [normalize_header(part) for part in parts if part]
    return _HEADER_PATH_SEPARATOR.join(part for part in normalized if part)


def display_header_path(parts: Sequence[str]) -> str:
    """Join the original header path for display (``"Sales | Q1"``)."""

    return _HEADER_PATH_SEPARATOR.join(part for part in parts if part)


def canonical_header_key(text: str) -> str:
    """Canonical matching key from a path, display name or existing key.

    Path levels are separated by ``|`` in the key form. Accepting the display
    separator (``"Sales | Q1"``), a raw normalized path (``"sales | q1"``) and
    an existing key (``"sales|q1"``) makes resolution call sites tolerant
    without weakening identity: the key is always derived from normalized
    text, never from position.
    """

    parts = [normalize_header(part) for part in text.split(_HEADER_KEY_SEPARATOR)]
    return _HEADER_KEY_SEPARATOR.join(part for part in parts if part)
