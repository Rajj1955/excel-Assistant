"""Pure, rules-based evidence extraction for Phase 3 static charts.

This module never opens a workbook and never decides a physical column. It
turns a chart request into unresolved :class:`~excel_assistant.schemas.nlu.ChartSpec`
evidence. Missing, unsupported or ambiguous parameters are withheld and
reported as stable warnings instead of being guessed.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Final

from excel_assistant.nlu.preprocessing import PreprocessedQuery
from excel_assistant.schemas.nlu import (
    ChartKind,
    ChartSpec,
    DetectedEntity,
    EntityKind,
    EntitySource,
)

_FIELD_TOKEN: Final[str] = r"[a-z][a-z0-9]*(?:[ _&/-][a-z0-9]+){0,5}"
_FIELD_TOKEN_RE: Final[re.Pattern[str]] = re.compile(_FIELD_TOKEN, re.IGNORECASE)

_CHART_CUE_RE: Final[re.Pattern[str]] = re.compile(
    r"\b(?:chart|graph|plot|visuali[sz]e|visuali[sz]ation)\b", re.IGNORECASE
)
_SPLIT_RE: Final[re.Pattern[str]] = re.compile(
    r"\b(?:by|over|per|against|versus|vs)\b", re.IGNORECASE
)
_LEAD_RE: Final[re.Pattern[str]] = re.compile(
    r"\b(?:of|showing|show|displaying|display|for)\b", re.IGNORECASE
)
_VALUE_SEPARATOR_RE: Final[re.Pattern[str]] = re.compile(
    r"\s*(?:,|\band\b)\s*", re.IGNORECASE
)

_TYPE_PATTERNS: Final[tuple[tuple[ChartKind, re.Pattern[str]], ...]] = (
    (ChartKind.BAR, re.compile(r"\b(?:bar|horizontal\s+bar)\b", re.IGNORECASE)),
    (ChartKind.COLUMN, re.compile(r"\b(?:column|vertical\s+bar)\b", re.IGNORECASE)),
    (
        ChartKind.LINE,
        re.compile(
            r"\bline\s+(?:chart|graph|plot)\b|\btrend\s+(?:chart|line)\b",
            re.IGNORECASE,
        ),
    ),
    (
        ChartKind.PIE,
        re.compile(r"\bpie\s+(?:chart|graph|plot)\b", re.IGNORECASE),
    ),
    (
        ChartKind.DOUGHNUT,
        re.compile(r"\b(?:doughnut|donut)\s+(?:chart|graph|plot)\b", re.IGNORECASE),
    ),
    (
        ChartKind.AREA,
        re.compile(r"\barea\s+(?:chart|graph|plot)\b", re.IGNORECASE),
    ),
)
_UNSUPPORTED_TYPE_PATTERNS: Final[
    tuple[tuple[ChartKind, re.Pattern[str]], ...]
] = (
    (ChartKind.SCATTER, re.compile(r"\b(?:scatter|bubble)\b", re.IGNORECASE)),
)
_AREA_CATEGORY_PREFIX_RE: Final[re.Pattern[str]] = re.compile(
    r"\b(?:by|over|per|against|versus|vs)\s+$", re.IGNORECASE
)

_QUOTED_TITLE_RE: Final[re.Pattern[str]] = re.compile(
    r"\b(?:(?:with\s+)?title(?:\s+is)?|titled|called)\s+"
    r"(?P<quote>\"[^\"]+\"|'[^']+'|`[^`]+`)",
    re.IGNORECASE,
)
_UNQUOTED_TITLE_RE: Final[re.Pattern[str]] = re.compile(
    r"\b(?:(?:with\s+)?title(?:\s+is)?|titled|called)\s+"
    r"(?P<title>[a-z0-9][a-z0-9 _&/'-]{0,79}?)"
    r"(?=\s*(?:,|\.|;|\bby\b|\bover\b|\bper\b|\bagainst\b|\bversus\b|\bvs\b|$))",
    re.IGNORECASE,
)

_FIELD_LEADING_STOPS: Final[frozenset[str]] = frozenset(
    {
        "a",
        "an",
        "and",
        "called",
        "chart",
        "column",
        "display",
        "displaying",
        "for",
        "graph",
        "line",
        "of",
        "or",
        "plot",
        "show",
        "showing",
        "the",
        "title",
        "titled",
        "visualise",
        "visualize",
    }
)
_FIELD_TRAILING_STOPS: Final[frozenset[str]] = frozenset(
    {
        "a",
        "an",
        "and",
        "called",
        "chart",
        "column",
        "graph",
        "line",
        "or",
        "plot",
        "the",
        "title",
        "titled",
    }
)


@dataclass(frozen=True)
class ChartParseResult:
    """Chart evidence plus the warnings raised while extracting it."""

    spec: ChartSpec
    warnings: tuple[str, ...] = ()


def _entity(
    preprocessed: PreprocessedQuery,
    *,
    start: int,
    end: int,
    value: str,
) -> DetectedEntity | None:
    if start >= end:
        return None
    raw_text = preprocessed.original_text(start, end).strip()
    if not raw_text:
        raw_text = preprocessed.normalized[start:end].strip()
    if not raw_text:
        return None
    return DetectedEntity(
        kind=EntityKind.COLUMN,
        raw_text=raw_text,
        value=value,
        confidence=0.94,
        source=EntitySource.RULE,
        span_start=start,
        span_end=end,
    )


def _clean_field(phrase: str) -> str:
    words = phrase.strip(" ,.;:!?").split()
    while words and words[0].casefold() in _FIELD_LEADING_STOPS:
        words.pop(0)
    while words and words[-1].casefold() in _FIELD_TRAILING_STOPS:
        words.pop()
    if not words:
        return ""
    candidate = " ".join(words)
    match = _FIELD_TOKEN_RE.fullmatch(candidate)
    return candidate if match is not None else ""


def _find_field_span(
    masked: str,
    phrase: str,
    *,
    start: int,
    end: int,
) -> tuple[int, int] | None:
    relative = masked.find(phrase.casefold(), start, end)
    if relative < 0:
        return None
    return relative, relative + len(phrase)


def _parse_title(
    preprocessed: PreprocessedQuery,
    warnings: list[str],
) -> tuple[str | None, list[tuple[int, int]]]:
    """Extract and mask an explicit chart title from normalized query text."""

    normalized = preprocessed.normalized
    titles: list[tuple[str, int, int]] = []
    spans: list[tuple[int, int]] = []
    for match in _QUOTED_TITLE_RE.finditer(normalized):
        raw = preprocessed.original_text(
            match.start("quote"), match.end("quote")
        ) or match.group("quote")
        title = raw.strip()[1:-1].strip()
        if title:
            titles.append((title, match.start("quote"), match.end("quote")))
        spans.append((match.start(), match.end()))
    quoted_spans = {(start, end) for _, start, end in titles}
    for match in _UNQUOTED_TITLE_RE.finditer(normalized):
        if any(
            match.start("title") < end and start < match.end("title")
            for start, end in quoted_spans
        ):
            continue
        title = (
            preprocessed.original_text(
                match.start("title"), match.end("title")
            )
            or match.group("title")
        ).strip()
        if title:
            titles.append((title, match.start("title"), match.end("title")))
        spans.append((match.start(), match.end()))

    distinct = list(dict.fromkeys(title.casefold() for title, _, _ in titles))
    if len(distinct) > 1:
        warnings.append(
            "ambiguous-chart-evidence: multiple distinct chart titles were "
            "requested; no title was selected."
        )
        return None, spans
    if not distinct:
        return None, spans
    for title, _, _ in titles:
        if title.casefold() == distinct[0]:
            return title, spans
    return None, spans  # pragma: no cover - unreachable after distinct match


def _detect_chart_type(
    normalized: str,
    warnings: list[str],
) -> ChartKind | None:
    unsupported = [
        kind
        for kind, pattern in _UNSUPPORTED_TYPE_PATTERNS
        if pattern.search(normalized) is not None
    ]
    if unsupported:
        warnings.append(
            "unsupported-chart-type: scatter and bubble charts are not supported; "
            "only bar, column, line, pie, doughnut and area charts are supported. "
            "No chart was created or substituted."
        )
        return None

    supported: list[ChartKind] = []
    for kind, pattern in _TYPE_PATTERNS:
        if pattern.search(normalized) is None:
            continue
        if kind is ChartKind.AREA and any(
            _AREA_CATEGORY_PREFIX_RE.search(normalized[: match.start()]) is not None
            for match in pattern.finditer(normalized)
        ):
            # "revenue by area chart" uses "area" as a category, not as a type.
            continue
        supported.append(kind)
    distinct = list(dict.fromkeys(kind.value for kind in supported))
    if len(distinct) > 1:
        warnings.append(
            "ambiguous-chart-evidence: multiple chart types were requested "
            f"({', '.join(distinct)}); no type was selected."
        )
        return None
    if distinct:
        return ChartKind(distinct[0])
    warnings.append(
        "missing-chart-type: the chart type must be stated explicitly as bar, "
        "column, line, pie, doughnut or area; no type was inferred."
    )
    return None


def _mask_spans(text: str, spans: list[tuple[int, int]]) -> str:
    if not spans:
        return text
    masked = list(text)
    for start, end in spans:
        for index in range(start, min(end, len(masked))):
            masked[index] = " "
    return "".join(masked)


def _parse_fields(
    preprocessed: PreprocessedQuery,
    masked: str,
    warnings: list[str],
) -> tuple[DetectedEntity | None, tuple[DetectedEntity, ...]]:
    cue = _CHART_CUE_RE.search(masked)
    if cue is None:
        warnings.append(
            "ambiguous-chart-evidence: no chart cue was found; field evidence "
            "was withheld."
        )
        return None, ()
    split = _SPLIT_RE.search(masked, cue.end())
    if split is None:
        warnings.append(
            "missing-chart-category: name exactly one category with by, over, "
            "per, against, versus or vs; no category was selected."
        )
        lead = _LEAD_RE.search(masked, cue.end())
        values_start = lead.end() if lead is not None else cue.end()
        values_end = len(masked)
        return None, _parse_value_fields(
            preprocessed, masked, values_start, values_end, warnings
        )

    category_match = re.match(
        rf"\s*(?:the\s+)?(?P<field>{_FIELD_TOKEN})",
        masked[split.end() :],
        re.IGNORECASE,
    )
    category_phrase = (
        _clean_field(category_match.group("field")) if category_match is not None else ""
    )
    category_span = (
        _find_field_span(
            masked,
            category_phrase,
            start=split.end(),
            end=len(masked),
        )
        if category_phrase
        else None
    )
    category: DetectedEntity | None = None
    if category_span is not None:
        category = _entity(
            preprocessed,
            start=category_span[0],
            end=category_span[1],
            value=category_phrase,
        )
    if category is None:
        warnings.append(
            "missing-chart-category: the category field after the separator "
            "could not be read; no category was selected."
        )
    elif _SPLIT_RE.search(masked, category.span_end or 0) is not None:
        warnings.append(
            "ambiguous-chart-evidence: more than one category separator was "
            "requested; only one category field is supported and none was "
            "selected."
        )
        category = None

    lead = _LEAD_RE.search(masked, cue.end(), split.start())
    values_start = lead.end() if lead is not None else cue.end()
    values = _parse_value_fields(
        preprocessed, masked, values_start, split.start(), warnings
    )
    return category, values


def _parse_value_fields(
    preprocessed: PreprocessedQuery,
    masked: str,
    start: int,
    end: int,
    warnings: list[str],
) -> tuple[DetectedEntity, ...]:
    values: list[DetectedEntity] = []
    seen: set[str] = set()
    for segment in _VALUE_SEPARATOR_RE.split(masked[start:end]):
        phrase = _clean_field(segment)
        if not phrase or phrase.casefold() in seen:
            continue
        span = _find_field_span(masked, phrase, start=start, end=end)
        if span is None:
            continue
        entity = _entity(
            preprocessed,
            start=span[0],
            end=span[1],
            value=phrase,
        )
        if entity is None:
            continue
        seen.add(phrase.casefold())
        values.append(entity)
    if not values:
        warnings.append(
            "missing-chart-value: name at least one numeric value field; no "
            "value was selected."
        )
    return tuple(values)


def parse_chart_evidence(preprocessed: PreprocessedQuery) -> ChartParseResult:
    """Build unresolved chart evidence without consulting a workbook."""

    normalized = preprocessed.normalized
    warnings: list[str] = []
    chart_type = _detect_chart_type(normalized, warnings)
    title, title_spans = _parse_title(preprocessed, warnings)
    masked = _mask_spans(normalized, title_spans)
    category, values = _parse_fields(preprocessed, masked, warnings)
    spec = ChartSpec(
        chart_type=chart_type,
        category_field=category,
        value_fields=values,
        title=title,
        warnings=tuple(warnings),
    )
    return ChartParseResult(spec=spec, warnings=tuple(warnings))
