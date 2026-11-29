"""Pure, rules-based evidence extraction for Phase 4 static pivots.

This module never opens a workbook, never resolves a physical column and never
chooses a plan. It turns a pivot request into unresolved
:class:`~excel_assistant.schemas.nlu.PivotSpec` evidence. Missing, conflicting
or unsupported parameters are withheld and reported as stable warnings instead
of being guessed.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Final

from excel_assistant.nlu.preprocessing import PreprocessedQuery
from excel_assistant.schemas.nlu import (
    AggregateFunction,
    ConditionGroup,
    ConditionSpec,
    DetectedEntity,
    EntityKind,
    EntitySource,
    OutputMode,
    PivotSpec,
    PivotTotalsSpec,
    PivotValueSpec,
)

_FIELD_TOKEN: Final[str] = r"[a-z][a-z0-9]*(?:[ _&/-][a-z0-9]+){0,5}"
_FIELD_TOKEN_RE: Final[re.Pattern[str]] = re.compile(_FIELD_TOKEN, re.IGNORECASE)

_PIVOT_CUE_RE: Final[re.Pattern[str]] = re.compile(
    r"\b(?:pivot(?:\s+table)?|summary\s+table|group\s+by)\b", re.IGNORECASE
)
_ROW_SEPARATOR_RE: Final[re.Pattern[str]] = re.compile(
    r"\b(?:by|per|over)\b", re.IGNORECASE
)
_COLUMN_SEPARATOR_RE: Final[re.Pattern[str]] = re.compile(
    r"\b(?:columns?|across)\b", re.IGNORECASE
)
_LEAD_RE: Final[re.Pattern[str]] = re.compile(
    r"\b(?:of|showing|show|displaying|display|for)\b", re.IGNORECASE
)
_LIST_SEPARATOR_RE: Final[re.Pattern[str]] = re.compile(
    r"\s*(?:,|\band\b)\s*", re.IGNORECASE
)

_RECIPE_ONLY_RE: Final[re.Pattern[str]] = re.compile(
    r"\brecipe[\s-]*only\b|\bonly\s+(?:a\s+)?recipe\b", re.IGNORECASE
)
_SUMMARY_TABLE_RE: Final[re.Pattern[str]] = re.compile(
    r"\bsummary\s+table\b|\bstatic\s+summary\b", re.IGNORECASE
)

_UNSUPPORTED_AGGREGATES: Final[
    tuple[tuple[str, re.Pattern[str]], ...]
] = (
    ("median", re.compile(r"\bmedian\b", re.IGNORECASE)),
    (
        "standard deviation",
        re.compile(
            r"\bstandard\s+deviation\b|\bstd(?:\s+dev(?:\s+iation)?)?\b",
            re.IGNORECASE,
        ),
    ),
    ("variance", re.compile(r"\bvariance\b", re.IGNORECASE)),
    ("percentile", re.compile(r"\bpercentile\b", re.IGNORECASE)),
)

_AGGREGATES: Final[
    tuple[tuple[AggregateFunction, re.Pattern[str]], ...]
] = (
    (AggregateFunction.SUM, re.compile(r"\b(?:sum|total)\b", re.IGNORECASE)),
    (AggregateFunction.AVERAGE, re.compile(r"\b(?:average|mean)\b", re.IGNORECASE)),
    (
        AggregateFunction.COUNT,
        re.compile(r"\b(?:count|number\s+of)\b", re.IGNORECASE),
    ),
    (AggregateFunction.MIN, re.compile(r"\b(?:min|minimum)\b", re.IGNORECASE)),
    (AggregateFunction.MAX, re.compile(r"\b(?:max|maximum)\b", re.IGNORECASE)),
)

_TOTALS_PATTERNS: Final[
    tuple[tuple[re.Pattern[str], str | tuple[str, ...], bool], ...]
] = (
    (
        re.compile(
            r"\bno\s+grand\s+totals?\b|\bwithout\s+grand\s+totals?\b|"
            r"\bgrand\s+totals?\s+off\b",
            re.IGNORECASE,
        ),
        "grand",
        False,
    ),
    (
        re.compile(r"\b(?:with\s+|include\s+)?grand\s+totals?\b", re.IGNORECASE),
        "grand",
        True,
    ),
    (
        re.compile(
            r"\bno\s+row\s+totals?\b|\bwithout\s+row\s+totals?\b|"
            r"\brow\s+totals?\s+off\b",
            re.IGNORECASE,
        ),
        "rows",
        False,
    ),
    (
        re.compile(r"\b(?:with\s+|include\s+)?row\s+totals?\b", re.IGNORECASE),
        "rows",
        True,
    ),
    (
        re.compile(
            r"\bno\s+column\s+totals?\b|\bwithout\s+column\s+totals?\b|"
            r"\bcolumn\s+totals?\s+off\b",
            re.IGNORECASE,
        ),
        "columns",
        False,
    ),
    (
        re.compile(r"\b(?:with\s+|include\s+)?column\s+totals?\b", re.IGNORECASE),
        "columns",
        True,
    ),
    (
        re.compile(r"\bno\s+totals?\b|\bwithout\s+totals?\b", re.IGNORECASE),
        ("rows", "columns", "grand"),
        False,
    ),
    (
        re.compile(r"\b(?:with|include)\s+totals?\b", re.IGNORECASE),
        "grand",
        True,
    ),
)

_FIELD_LEADING_STOPS: Final[frozenset[str]] = frozenset(
    {
        "a",
        "an",
        "and",
        "across",
        "average",
        "by",
        "column",
        "count",
        "columns",
        "display",
        "displaying",
        "for",
        "max",
        "maximum",
        "mean",
        "min",
        "minimum",
        "number",
        "of",
        "or",
        "over",
        "per",
        "pivot",
        "row",
        "sum",
        "total",
        "rows",
        "show",
        "showing",
        "summary",
        "table",
        "the",
        "value",
        "values",
        "with",
    }
)
_FIELD_TRAILING_STOPS: Final[frozenset[str]] = frozenset(
    {
        "a",
        "an",
        "and",
        "column",
        "columns",
        "max",
        "maximum",
        "mean",
        "min",
        "minimum",
        "number",
        "of",
        "or",
        "pivot",
        "row",
        "rows",
        "sum",
        "summary",
        "total",
        "table",
        "the",
        "value",
        "values",
        "where",
        "with",
    }
)


@dataclass(frozen=True)
class PivotParseResult:
    """Pivot evidence plus the warnings raised while extracting it."""

    spec: PivotSpec
    warnings: tuple[str, ...] = ()


def has_pivot_cue(preprocessed: PreprocessedQuery) -> bool:
    """Whether the text explicitly asks for a pivot-style operation."""

    return _PIVOT_CUE_RE.search(preprocessed.normalized) is not None


def _mask_spans(text: str, spans: list[tuple[int, int]]) -> str:
    if not spans:
        return text
    masked = list(text)
    for start, end in spans:
        for index in range(start, min(end, len(masked))):
            masked[index] = " "
    return "".join(masked)


def _clean_field(phrase: str) -> str:
    words = phrase.strip(" ,.;:!?=<>\"'").split()
    while words and words[0].casefold() in _FIELD_LEADING_STOPS:
        words.pop(0)
    while words and words[-1].casefold() in _FIELD_TRAILING_STOPS:
        words.pop()
    if not words:
        return ""
    candidate = " ".join(words)
    return candidate if _FIELD_TOKEN_RE.fullmatch(candidate) is not None else ""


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


def _split_segments(
    masked: str,
    start: int,
    end: int,
) -> list[tuple[int, int]]:
    segments: list[tuple[int, int]] = []
    cursor = start
    if start >= end:
        return segments
    for match in _LIST_SEPARATOR_RE.finditer(masked, start, end):
        if match.start() > cursor:
            segments.append((cursor, match.start()))
        cursor = match.end()
    if cursor < end:
        segments.append((cursor, end))
    return segments


def _literal_spans(normalized: str, value: object) -> list[tuple[int, int]]:
    if not isinstance(value, str):
        return []
    text = value.strip().casefold()
    if len(text) < 2:
        return []
    return [match.span() for match in re.finditer(re.escape(text), normalized)]


def _condition_spans(
    normalized: str,
    conditions: tuple[ConditionSpec, ...],
    group: ConditionGroup | None,
) -> list[tuple[int, int]]:
    spans: list[tuple[int, int]] = []

    def visit_condition(condition: ConditionSpec) -> None:
        field = condition.field
        if field.span_start is not None and field.span_end is not None:
            spans.append((field.span_start, field.span_end))
        for value in (
            condition.value,
            condition.upper_value,
            *condition.values,
        ):
            spans.extend(_literal_spans(normalized, value))

    def visit_group(item: ConditionSpec | ConditionGroup) -> None:
        if hasattr(item, "conditions"):
            for child in item.conditions:
                visit_group(child)
        else:
            visit_condition(item)  # type: ignore[arg-type]

    for condition in conditions:
        visit_condition(condition)
    if group is not None:
        visit_group(group)
    return spans


def _parse_output_mode(
    normalized: str,
    field_spans: list[tuple[int, int]],
    cue_spans: list[tuple[int, int]],
    warnings: list[str],
) -> OutputMode | None:
    recipe_spans = [match.span() for match in _RECIPE_ONLY_RE.finditer(normalized)]
    summary_spans = [match.span() for match in _SUMMARY_TABLE_RE.finditer(normalized)]
    for span in recipe_spans:
        field_spans.append(span)
        cue_spans.append(span)
    for span in summary_spans:
        field_spans.append(span)

    if recipe_spans:
        warnings.append(
            "unsupported-pivot-output-mode: recipe-only pivots are not supported; "
            "only summary_table output is available. No output mode was selected."
        )
        return None
    if summary_spans:
        return OutputMode.SUMMARY_TABLE
    return None


def _parse_unsupported_aggregates(
    normalized: str,
    field_spans: list[tuple[int, int]],
    cue_spans: list[tuple[int, int]],
    warnings: list[str],
) -> None:
    names: list[str] = []
    for name, pattern in _UNSUPPORTED_AGGREGATES:
        matches = list(pattern.finditer(normalized))
        if not matches:
            continue
        names.append(name)
        for match in matches:
            field_spans.append(match.span())
            cue_spans.append(match.span())
    if names:
        warnings.append(
            "unsupported-pivot-aggregate: "
            + ", ".join(names)
            + " are not supported; no aggregate was selected for those fields."
        )


def _parse_totals(
    normalized: str,
    field_spans: list[tuple[int, int]],
    cue_spans: list[tuple[int, int]],
    warnings: list[str],
) -> PivotTotalsSpec:
    votes: dict[str, set[bool]] = {
        "rows": set(),
        "columns": set(),
        "grand": set(),
    }
    negative_spans: list[tuple[int, int]] = []
    negative_patterns = tuple(item for item in _TOTALS_PATTERNS if item[2] is False)
    positive_patterns = tuple(item for item in _TOTALS_PATTERNS if item[2] is True)

    # Negative instructions take precedence. Without masking them first, the
    # positive "grand totals" pattern also matches inside "without grand
    # totals", producing a false True vote and a false ambiguity warning.
    for pattern, targets, value in negative_patterns:
        for match in pattern.finditer(normalized):
            negative_spans.append(match.span())
            field_spans.append(match.span())
            cue_spans.append(match.span())
            keys = (targets,) if isinstance(targets, str) else targets
            for key in keys:
                votes[key].add(value)

    positive_text = _mask_spans(normalized, negative_spans)
    for pattern, targets, value in positive_patterns:
        for match in pattern.finditer(positive_text):
            field_spans.append(match.span())
            cue_spans.append(match.span())
            keys = (targets,) if isinstance(targets, str) else targets
            for key in keys:
                votes[key].add(value)

    values: dict[str, bool | None] = {}
    for key in ("rows", "columns", "grand"):
        if len(votes[key]) > 1:
            warnings.append(
                f"ambiguous-pivot-evidence: conflicting {key} totals were "
                "requested; no value was selected."
            )
            values[key] = None
        elif votes[key]:
            values[key] = next(iter(votes[key]))
        else:
            values[key] = None
    return PivotTotalsSpec(**values)


def _extract_aggregate(
    segment: str,
    warnings: list[str],
) -> tuple[AggregateFunction | None, str]:
    matches: list[tuple[AggregateFunction, re.Match[str]]] = []
    for function, pattern in _AGGREGATES:
        match = pattern.search(segment)
        if match is not None:
            matches.append((function, match))
    distinct = list(dict.fromkeys(function for function, _ in matches))
    if len(distinct) > 1:
        warnings.append(
            "ambiguous-pivot-evidence: multiple aggregate functions were "
            "requested for one value; no aggregate was selected."
        )
        function = None
    elif distinct:
        function = distinct[0]
    else:
        function = None
    masked = _mask_spans(segment, [match.span() for _, match in matches])
    return function, masked


def _parse_values(
    preprocessed: PreprocessedQuery,
    masked: str,
    start: int,
    end: int,
    warnings: list[str],
) -> tuple[PivotValueSpec, ...]:
    values: list[PivotValueSpec] = []
    seen: set[tuple[str, AggregateFunction | None]] = set()
    for seg_start, seg_end in _split_segments(masked, start, end):
        function, remaining = _extract_aggregate(
            masked[seg_start:seg_end], warnings
        )
        phrase = _clean_field(remaining)
        identity = (phrase.casefold(), function)
        if not phrase or identity in seen:
            continue
        relative = masked.find(phrase.casefold(), seg_start, seg_end)
        if relative < 0:
            continue
        entity = _entity(
            preprocessed,
            start=relative,
            end=relative + len(phrase),
            value=phrase,
        )
        if entity is None:
            continue
        seen.add(identity)
        values.append(PivotValueSpec(field=entity, function=function))
    if not values:
        warnings.append(
            "missing-pivot-value: name at least one value field; no value "
            "was selected."
        )
    return tuple(values)


def _parse_fields_with_warning(
    preprocessed: PreprocessedQuery,
    masked: str,
    start: int,
    end: int,
    warnings: list[str],
    *,
    missing_warning: str,
) -> tuple[DetectedEntity, ...]:
    fields: list[DetectedEntity] = []
    seen: set[str] = set()
    for seg_start, seg_end in _split_segments(masked, start, end):
        phrase = _clean_field(masked[seg_start:seg_end])
        if not phrase or phrase.casefold() in seen:
            continue
        relative = masked.find(phrase.casefold(), seg_start, seg_end)
        if relative < 0:
            continue
        entity = _entity(
            preprocessed,
            start=relative,
            end=relative + len(phrase),
            value=phrase,
        )
        if entity is None:
            continue
        seen.add(phrase.casefold())
        fields.append(entity)
    if not fields:
        warnings.append(missing_warning)
    return tuple(fields)


def parse_pivot_evidence(
    preprocessed: PreprocessedQuery,
    *,
    conditions: tuple[ConditionSpec, ...] = (),
    condition_group: ConditionGroup | None = None,
) -> PivotParseResult:
    """Build unresolved pivot evidence without consulting a workbook."""

    normalized = preprocessed.normalized
    warnings: list[str] = []
    field_spans: list[tuple[int, int]] = []
    cue_spans: list[tuple[int, int]] = []

    output_mode = _parse_output_mode(
        normalized, field_spans, cue_spans, warnings
    )
    _parse_unsupported_aggregates(normalized, field_spans, cue_spans, warnings)
    totals = _parse_totals(normalized, field_spans, cue_spans, warnings)

    field_spans.extend(_condition_spans(normalized, conditions, condition_group))
    if condition_group is not None:
        warnings.append(
            "ambiguous-pivot-evidence: grouped or negated filters are not "
            "supported as pivot filter evidence; filters were withheld."
        )

    cue_masked = _mask_spans(normalized, cue_spans)
    cue = _PIVOT_CUE_RE.search(cue_masked)
    if cue is not None:
        field_spans.append(cue.span())
        cue_start = cue.start()
        cue_end = cue.end()
    else:
        # The rules layer also classifies explicit grouped aggregates such as
        # "sum salary by department" as pivot requests. The separator and
        # aggregate words are sufficient evidence even without a pivot cue.
        cue_start = 0
        cue_end = 0
    row_separator = _ROW_SEPARATOR_RE.search(cue_masked, cue_end)
    column_separator = _COLUMN_SEPARATOR_RE.search(cue_masked, cue_end)
    for match in (row_separator, column_separator):
        if match is not None:
            field_spans.append(match.span())

    group_by_cue = cue is not None and cue.group().casefold().endswith("by")
    aggregate_match: re.Match[str] | None = None
    if group_by_cue:
        for _, pattern in _AGGREGATES:
            match = pattern.search(cue_masked, cue_end)
            if match is not None and (
                aggregate_match is None or match.start() < aggregate_match.start()
            ):
                aggregate_match = match
        if aggregate_match is not None:
            values_start = aggregate_match.start()
            values_end = (
                column_separator.start()
                if column_separator is not None
                and column_separator.start() > aggregate_match.start()
                else len(cue_masked)
            )
            field_spans.append(aggregate_match.span())
        else:
            lead_before: re.Match[str] | None = None
            for match in _LEAD_RE.finditer(cue_masked, 0, cue_start):
                lead_before = match
            values_start = lead_before.end() if lead_before is not None else 0
            values_end = cue_start
            if lead_before is not None:
                field_spans.append(lead_before.span())
        values = _parse_values(
            preprocessed,
            _mask_spans(normalized, field_spans),
            values_start,
            values_end,
            warnings,
        )
    else:
        boundaries = [
            match.start()
            for match in (row_separator, column_separator)
            if match is not None
        ]
        first_boundary = min(boundaries) if boundaries else len(cue_masked)
        lead = _LEAD_RE.search(cue_masked, cue_end, first_boundary)
        values_start = lead.end() if lead is not None else cue_end
        values_end = first_boundary
        if lead is not None:
            field_spans.append(lead.span())
        values = _parse_values(
            preprocessed,
            _mask_spans(normalized, field_spans),
            values_start,
            values_end,
            warnings,
        )

    field_masked = _mask_spans(normalized, field_spans)
    rows: tuple[DetectedEntity, ...] = ()
    columns: tuple[DetectedEntity, ...] = ()

    if group_by_cue:
        row_end = (
            aggregate_match.start()
            if aggregate_match is not None
            else len(field_masked)
        )
        if (
            column_separator is not None
            and cue_end < column_separator.start() < row_end
        ):
            row_end = column_separator.start()
        rows = _parse_fields_with_warning(
            preprocessed,
            field_masked,
            cue_end,
            row_end,
            warnings,
            missing_warning=(
                "missing-pivot-row: the row field after the separator could "
                "not be read; no row was selected."
            ),
        )
    elif row_separator is None:
        warnings.append(
            "missing-pivot-row: name exactly one or more row fields with by, "
            "per or over; no row was selected."
        )
    elif _ROW_SEPARATOR_RE.search(cue_masked, row_separator.end()) is not None:
        warnings.append(
            "ambiguous-pivot-evidence: more than one row separator was "
            "requested; no row field was selected."
        )
    else:
        row_end = (
            column_separator.start()
            if column_separator is not None
            and column_separator.start() > row_separator.start()
            else len(field_masked)
        )
        rows = _parse_fields_with_warning(
            preprocessed,
            field_masked,
            row_separator.end(),
            row_end,
            warnings,
            missing_warning=(
                "missing-pivot-row: the row field after the separator could "
                "not be read; no row was selected."
            ),
        )

    if column_separator is not None:
        if (
            _COLUMN_SEPARATOR_RE.search(cue_masked, column_separator.end())
            is not None
        ):
            warnings.append(
                "ambiguous-pivot-evidence: more than one column separator was "
                "requested; no column field was selected."
            )
        else:
            column_end = len(field_masked)
            if (
                row_separator is not None
                and row_separator.start() > column_separator.start()
            ):
                column_end = row_separator.start()
            elif (
                group_by_cue
                and aggregate_match is not None
                and aggregate_match.start() > column_separator.start()
            ):
                column_end = aggregate_match.start()
            columns = _parse_fields_with_warning(
                preprocessed,
                field_masked,
                column_separator.end(),
                column_end,
                warnings,
                missing_warning=(
                    "ambiguous-pivot-evidence: the column field after the "
                    "separator could not be read; no column was selected."
                ),
            )

    spec = PivotSpec(
        rows=rows,
        columns=columns,
        values=values,
        filters=() if condition_group is not None else tuple(conditions),
        totals=totals,
        output_mode=output_mode,
        warnings=tuple(warnings),
    )
    return PivotParseResult(spec=spec, warnings=tuple(warnings))
