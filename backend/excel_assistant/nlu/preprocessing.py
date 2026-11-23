"""Negation-safe query preprocessing.

The preprocessor is deliberately conservative:

* No word is ever removed. Stopwords, negation cues (``not``, ``no``,
  ``without``, ``excluding``, ``except``, ``neither``) and comparison phrases
  (``less than``, ``greater than``) survive in ``normalized`` and in
  ``tokens``. Downstream components may choose to ignore them, but they can
  never lose them by accident.
* Only typographic variants and contractions are rewritten, because the rule
  layer needs a canonical surface form. ``don't`` becomes ``do not`` and the
  negation word remains.
* Whitespace is collapsed and casing is folded. Punctuation is preserved
  except for typographic quotes/dashes/mathematical symbols that are mapped to
  their ASCII equivalents.

Spans in :class:`Token` and in :meth:`PreprocessedQuery.original_span` refer to
the original query, so detected evidence can still be highlighted correctly.
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from typing import Final

from excel_assistant.errors import EmptyQueryError

_TOKEN_PATTERN: Final[re.Pattern[str]] = re.compile(r"\S+", re.UNICODE)

#: Typographic variants that would otherwise split a match. Each replacement
#: is length-preserving except for the mathematical symbols, which expand; the
#: offset map below handles both cases.
_TYPOGRAPHIC_TRANSLATION: Final[dict[int, str]] = str.maketrans(
    {
        "\u2018": "'",
        "\u2019": "'",
        "\u201a": "'",
        "\u201b": "'",
        "\u201c": '"',
        "\u201d": '"',
        "\u201e": '"',
        "\u2013": "-",
        "\u2014": "-",
        "\u2212": "-",
        "\u00a0": " ",
        "\u2265": ">=",
        "\u2264": "<=",
        "\u2260": "!=",
    }
)

#: Contractions are expanded, never deleted. Order matters: the irregular
#: forms must be handled before the generic ``n't`` rule.
_CONTRACTIONS: Final[tuple[tuple[re.Pattern[str], str], ...]] = (
    (re.compile(r"\bwon't\b"), "will not"),
    (re.compile(r"\bcan't\b"), "can not"),
    (re.compile(r"\bcannot\b"), "can not"),
    (re.compile(r"\bshan't\b"), "shall not"),
    (re.compile(r"\blet's\b"), "let us"),
    (re.compile(r"\bi'm\b"), "i am"),
    (re.compile(r"n't\b"), " not"),
)


@dataclass(frozen=True)
class Token:
    """One whitespace-delimited token of the normalized query.

    ``text`` is the normalized token, which can contain a space when a
    contraction expanded (``"don't"`` -> ``"do not"``). ``original_text`` and
    the original span always refer to the user's raw query.
    """

    index: int
    text: str
    start: int
    end: int
    original_text: str
    original_start: int
    original_end: int

    @property
    def core(self) -> str:
        """Token without surrounding punctuation, for cue comparisons."""

        return self.text.strip(".,;:!?()[]{}\"'").strip()


@dataclass(frozen=True)
class PreprocessedQuery:
    """Normalized query plus a character-to-original offset map."""

    raw: str
    normalized: str
    tokens: tuple[Token, ...]
    _origin_spans: tuple[tuple[int, int], ...] = field(repr=False, compare=False)

    def original_span(self, start: int, end: int) -> tuple[int, int] | None:
        """Map a normalized ``[start, end)`` span back to the raw query."""

        if start < 0 or end > len(self._origin_spans) or start >= end:
            return None
        return (self._origin_spans[start][0], self._origin_spans[end - 1][1])

    def original_text(self, start: int, end: int) -> str:
        """Raw-query slice for a normalized span, with a safe fallback."""

        span = self.original_span(start, end)
        if span is None:
            return self.normalized[start:end]
        return self.raw[span[0] : span[1]]

    @property
    def token_texts(self) -> tuple[str, ...]:
        return tuple(token.text for token in self.tokens)


def _expand_contractions(text: str) -> str:
    for pattern, replacement in _CONTRACTIONS:
        text = pattern.sub(replacement, text)
    return text


def preprocess_query(raw: str) -> PreprocessedQuery:
    """Normalize a query without removing any content.

    Raises :class:`~excel_assistant.errors.EmptyQueryError` for non-string or
    whitespace-only input. The function is pure and deterministic.
    """

    if not isinstance(raw, str):
        raise EmptyQueryError(
            "Query must be a string",
            details={"type": type(raw).__name__},
        )
    if not raw.strip():
        raise EmptyQueryError("Query is empty", details={"query": raw})

    normalized_parts: list[str] = []
    origin_spans: list[tuple[int, int]] = []
    previous_end = 0

    for match in _TOKEN_PATTERN.finditer(raw):
        if normalized_parts:
            # One canonical space between tokens. It maps to the original
            # whitespace run so a span that starts at a token is not shifted.
            normalized_parts.append(" ")
            origin_spans.append((previous_end, match.start()))

        surface = unicodedata.normalize("NFKC", match.group(0))
        surface = surface.translate(_TYPOGRAPHIC_TRANSLATION).lower()
        expanded = _expand_contractions(surface)
        normalized_parts.append(expanded)

        # Preserve exact character offsets whenever the transformation did not
        # change the token length. Expansions (contractions, ``<=`` for ``≤``)
        # fall back to the whole original token span, which still maps every
        # match back inside the correct token.
        if len(expanded) == len(match.group(0)):
            origin_spans.extend(
                (match.start() + index, match.start() + index + 1)
                for index in range(len(expanded))
            )
        else:
            origin_spans.extend([(match.start(), match.end())] * len(expanded))
        previous_end = match.end()

    normalized = "".join(normalized_parts)
    tokens: list[Token] = []
    for index, match in enumerate(_TOKEN_PATTERN.finditer(normalized)):
        span = (
            (
                origin_spans[match.start()][0],
                origin_spans[match.end() - 1][1],
            )
            if match.start() < len(origin_spans)
            else (0, 0)
        )
        tokens.append(
            Token(
                index=index,
                text=match.group(0),
                start=match.start(),
                end=match.end(),
                original_text=raw[span[0] : span[1]],
                original_start=span[0],
                original_end=span[1],
            )
        )

    return PreprocessedQuery(
        raw=raw,
        normalized=normalized,
        tokens=tuple(tokens),
        _origin_spans=tuple(origin_spans),
    )
