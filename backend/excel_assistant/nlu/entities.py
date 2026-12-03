"""Rule-based entity, sort and modifier extraction.

Entity extraction produces evidence, not resolutions. A column candidate is
just the user's phrase; the workbook-aware resolver in a later step decides
which physical column it denotes. Sort extraction and modifier extraction stay
independent from condition parsing so a query can combine a filter, an
aggregate and a sort without one stage overwriting another.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Final

from excel_assistant.nlu.conditions import ConditionParseResult
from excel_assistant.nlu.negation import NegationAnalysis
from excel_assistant.nlu.preprocessing import PreprocessedQuery
from excel_assistant.nlu.values import COUNT_TOKEN_SOURCE, parse_count
from excel_assistant.schemas.nlu import (
    AggregateFunction,
    ComparisonOperator,
    ComparisonSpec,
    DetectedEntity,
    EntityKind,
    EntitySource,
    Intent,
    ModifierSpec,
    NegationScope,
    ProfileSpec,
    ReferenceKind,
    SortDirection,
    SortSpec,
    SuperlativeKind,
)

_AGGREGATE_CUES: Final[dict[AggregateFunction, re.Pattern[str]]] = {
    AggregateFunction.SUM: re.compile(r"\b(?:sum|total|add\s+up|sum\s+up)\b"),
    AggregateFunction.AVERAGE: re.compile(r"\b(?:average|mean|avg)\b"),
    AggregateFunction.COUNT: re.compile(r"\b(?:count|number\s+of|how\s+many)\b"),
    AggregateFunction.MIN: re.compile(
        r"(?<!at\s)\b(?:minimum|min|lowest|smallest|least)\b"
    ),
    AggregateFunction.MAX: re.compile(r"\b(?:maximum|max|highest|largest|greatest)\b"),
}

_TARGET_STOP_WORDS: Final[frozenset[str]] = frozenset(
    {
        "the",
        "a",
        "an",
        "of",
        "for",
        "from",
        "in",
        "on",
        "by",
        "per",
        "across",
        "each",
        "every",
        "where",
        "with",
        "having",
        "that",
        "who",
        "which",
        "and",
        "or",
        "but",
        "sorted",
        "sort",
        "order",
        "ordered",
        "descending",
        "ascending",
        "desc",
        "asc",
        "grouped",
        "group",
        "column",
        "field",
        "please",
        "show",
        "list",
        "display",
        "give",
        "me",
        "what",
        "which",
        "is",
        "are",
        "was",
        "were",
        "do",
        "does",
        "did",
        "not",
    }
)

_ROW_NOUNS: Final[frozenset[str]] = frozenset(
    {
        "row",
        "rows",
        "record",
        "records",
        "employee",
        "employees",
        "customer",
        "customers",
        "product",
        "products",
        "item",
        "items",
        "entry",
        "entries",
        "person",
        "people",
        "staff",
        "data",
        "value",
        "values",
        "number",
        "numbers",
    }
)

_SHEET_NAME = (
    r"[\"']?(?P<sheet>[a-z0-9][a-z0-9_&.-]*(?:\s+[a-z0-9][a-z0-9_&.-]*){0,3})[\"']?"
)

_SHEET_PATTERNS: Final[tuple[re.Pattern[str], ...]] = (
    re.compile(
        rf"\b(?:in|on|from)\s+(?:the\s+)?(?:sheet|worksheet|tab)\s+"
        rf"(?:called\s+|named\s+)?{_SHEET_NAME}",
        re.IGNORECASE,
    ),
    re.compile(
        rf"{_SHEET_NAME}\s+(?:sheet|worksheet|tab)\b",
        re.IGNORECASE,
    ),
)

_SHEET_BOUNDARIES: Final[frozenset[str]] = frozenset(
    {
        "the",
        "a",
        "an",
        "in",
        "on",
        "at",
        "from",
        "for",
        "of",
        "with",
        "where",
        "and",
        "or",
        "all",
    }
)

_SHEET_TRAILING_STOP: Final[frozenset[str]] = frozenset(
    {
        "the",
        "a",
        "an",
        "in",
        "on",
        "at",
        "from",
        "for",
        "of",
        "with",
        "where",
        "and",
        "or",
        "all",
        "column",
        "columns",
        "field",
        "fields",
    }
)

_PROFILE_CUE: Final[re.Pattern[str]] = re.compile(
    r"\b(?:"
    r"tell\s+me\s+(?:about|of)"
    r"|(?:show|give)\s+(?:me\s+)?(?:the\s+)?"
    r"(?:info|information|details?|profile|record|data)\s+"
    r"(?:for|on|about|of)"
    r"|(?:profile|details?|info|information)\s+(?:for|on|about|of)"
    r")\s+(?P<target>[a-z][a-z0-9'.-]*(?:\s+[a-z][a-z0-9'.-]*){0,3})",
    re.IGNORECASE,
)

_PROFILE_TARGET_STOP: Final[frozenset[str]] = frozenset(
    {
        "the",
        "a",
        "an",
        "in",
        "on",
        "at",
        "from",
        "for",
        "of",
        "with",
        "who",
        "that",
        "which",
        "and",
        "or",
        "salary",
        "department",
        "location",
        "details",
        "detail",
        "info",
        "information",
        "profile",
        "record",
        "records",
        "data",
        "sheet",
        "sheets",
        "column",
        "columns",
        "field",
        "fields",
        "employees",
        "employee",
        "customers",
        "customer",
        "products",
        "product",
        "rows",
        "row",
        "records",
        "record",
        "people",
        "person",
        "staff",
        "entries",
        "entry",
        "items",
        "item",
        "values",
        "value",
        "numbers",
        "number",
    }
)

_SORT_BY: Final[re.Pattern[str]] = re.compile(
    r"\b(?:sort(?:ed)?|order(?:ed)?|arrange(?:d)?|rank(?:ed)?)\s+"
    r"(?:the\s+)?(?:rows?|records?|data|table|results?|employees?|items?|"
    r"customers?|products?)?\s*(?:by|on)\s+(?P<keys>.+?)(?=\.|$)",
    re.IGNORECASE,
)

_TOP_LIMIT: Final[re.Pattern[str]] = re.compile(
    rf"\b(?P<kind>top|bottom|first|last)\s+(?P<count>{COUNT_TOKEN_SOURCE})\b"
    r"(?:\s+(?:rows?|records?|employees?|items?|customers?|products?|entries?|people))?"
    r"(?:\s+(?:by|on)\s+(?P<field>[a-z][a-z0-9]*(?:[ _&/-][a-z0-9]+){0,4}))?",
    re.IGNORECASE,
)

_SUPERLATIVE_ROW: Final[re.Pattern[str]] = re.compile(
    r"\b(?:employees?|rows?|records?|customers?|products?|items?|people|"
    r"persons?|entries?)\b.*?\b(?:with|having|by)\b\s+(?:the\s+)?"
    r"(?P<sup>highest|lowest|largest|smallest|greatest|maximum|minimum)\s+"
    r"(?P<field>[a-z][a-z0-9]*(?:[ _&/-][a-z0-9]+){0,4})",
    re.IGNORECASE,
)

_SUPERLATIVE_COLUMN: Final[re.Pattern[str]] = re.compile(
    r"\b(?:the\s+)?(?P<sup>highest|lowest|largest|smallest|greatest|maximum|minimum)\s+"
    r"(?P<field>[a-z][a-z0-9]*(?:[ _&/-][a-z0-9]+){0,4})"
    r"(?:\s+(?:employees?|rows?|records?|customers?|products?|items?|people|"
    r"entries?))?",
    re.IGNORECASE,
)

#: A written-out or digit count attached to a row noun. It only supplies a
#: sort limit when the query also carries an ordering cue such as a superlative
#: or an explicit top/bottom phrase.
_EXPLICIT_ROW_COUNT: Final[re.Pattern[str]] = re.compile(
    rf"\b(?P<count>{COUNT_TOKEN_SOURCE})\s+(?:the\s+)?"
    r"(?:rows?|records?|employees?|items?|customers?|products?|entries?|people)\b",
    re.IGNORECASE,
)

#: Prepositional value evidence after an aggregate target. The workbook-aware
#: planner binds these values to columns; NLU never names a column it cannot
#: see. Sheet references and explicit `where` clauses are excluded by callers.
_AGGREGATE_VALUE_CLAUSE: Final[re.Pattern[str]] = re.compile(
    r"\b(?:for|in|of)\s+"
    r"(?P<value>[a-z][a-z0-9]*"
    r"(?:\s+(?!in\b|for\b|of\b|on\b|where\b|having\b|with\b|and\b|or\b)"
    r"[a-z][a-z0-9]*){0,3})",
    re.IGNORECASE,
)

#: A coordinated continuation of the same value list: "Bangalore and Mumbai",
#: "Ananya Rao, Tara Singh". Only literal-looking phrases are consumed so a
#: following explicit predicate ("and Month is January") is left untouched.
_AGGREGATE_VALUE_CONTINUATION: Final[re.Pattern[str]] = re.compile(
    r"\s*(?:,|;|\band\b|\bor\b|&|\+)\s*"
    r"(?P<value>[a-z][a-z0-9]*"
    r"(?:\s+(?!in\b|for\b|of\b|on\b|where\b|having\b|with\b|and\b|or\b|"
    r"is\b|are\b|was\b|were\b|that\b|who\b|which\b)"
    r"[a-z][a-z0-9]*){0,3})",
    re.IGNORECASE,
)

#: A coordinated continuation whose captured phrase is immediately followed by
#: a predicate is clause text ("and Month is January"), not another value.
_AGGREGATE_VALUE_PREDICATE: Final[re.Pattern[str]] = re.compile(
    r"^(?:is|are|was|were|equals?|not\b|<>|!=|>=|<=|[<>=])",
    re.IGNORECASE,
)

#: Predicate function words that signal the continuation is clause text, not a
#: second literal value.
_AGGREGATE_VALUE_CONTINUATION_REJECT: Final[frozenset[str]] = frozenset(
    {
        "is",
        "are",
        "was",
        "were",
        "equals",
        "equal",
        "not",
        "than",
        "then",
        "where",
        "having",
        "whose",
        "that",
        "who",
        "which",
    }
)

_AGGREGATE_VALUE_STOP: Final[frozenset[str]] = frozenset(
    {
        "the",
        "a",
        "an",
        "department",
        "departments",
        "location",
        "locations",
        "region",
        "regions",
        "city",
        "cities",
        "month",
        "months",
        "year",
        "years",
        "sheet",
        "sheets",
        "worksheet",
        "worksheets",
        "tab",
        "tabs",
        "workbook",
        "sorted",
        "sort",
        "order",
        "ordered",
        "descending",
        "ascending",
        "where",
        "having",
        "with",
        "in",
        "for",
        "of",
        "on",
        "and",
        "or",
        "employees",
        "employee",
        "rows",
        "row",
        "records",
        "record",
        "people",
        "person",
        "staff",
        "entries",
        "entry",
        "items",
        "item",
        "data",
    }
)

_DIRECTION_WORDS: Final[re.Pattern[str]] = re.compile(
    r"\b(?P<direction>ascending|descending|asc|desc|"
    r"highest\s+first|lowest\s+first|largest\s+first|smallest\s+first|"
    r"highest\s+to\s+lowest|lowest\s+to\s+highest|"
    r"a\s+to\s+z|z\s+to\s+a)\b",
    re.IGNORECASE,
)

_AGGREGATE_COMPARISON: Final[re.Pattern[str]] = re.compile(
    r"\b(?P<op>more|greater|higher|over|above|less|lower|below|under)\s+than\s+"
    r"(?:the\s+)?(?P<agg>average|mean|total|sum|minimum|min|maximum|max)\b"
    r"(?:\s+(?:of|for)\s+(?:the\s+)?(?P<field>[a-z][a-z0-9]*(?:[ _&/-][a-z0-9]+){0,4}))?",
    re.IGNORECASE,
)

_BARE_AGGREGATE_COMPARISON: Final[re.Pattern[str]] = re.compile(
    r"\b(?P<op>above|below|over|under)\s+(?:the\s+)?"
    r"(?P<agg>average|mean|total)\b",
    re.IGNORECASE,
)


@dataclass(frozen=True)
class EntityExtraction:
    """Entities plus sort and modifier evidence for one query."""

    entities: tuple[DetectedEntity, ...] = ()
    sorts: tuple[SortSpec, ...] = ()
    modifiers: ModifierSpec = field(default_factory=ModifierSpec)
    warnings: tuple[str, ...] = ()


def _entity(
    preprocessed: PreprocessedQuery,
    *,
    kind: EntityKind,
    start: int,
    end: int,
    value: object,
    confidence: float = 0.9,
) -> DetectedEntity:
    raw_text = preprocessed.original_text(start, end)
    if not raw_text:
        raw_text = preprocessed.normalized[start:end]
    return DetectedEntity(
        kind=kind,
        raw_text=raw_text,
        value=value,  # type: ignore[arg-type]
        confidence=confidence,
        source=EntitySource.RULE,
        span_start=start,
        span_end=end,
    )


def _trim_target(text: str) -> str:
    words = text.strip(" ,.;:").split()
    while words and words[-1] in {"column", "field", "values", "value"}:
        words.pop()
    return " ".join(words)


def _target_after(preprocessed: PreprocessedQuery, cue_end: int) -> DetectedEntity | None:
    text = preprocessed.normalized
    match = re.match(
        r"\s*(?:of|for|across|from)?\s*(?:the\s+)?"
        r"(?P<target>[a-z][a-z0-9]*(?:[ _&/-][a-z0-9]+){0,5})",
        text[cue_end:],
    )
    if match is None:
        return None
    target_start = cue_end + match.start("target")
    target_end = cue_end + match.end("target")
    raw_target = text[target_start:target_end]

    words: list[str] = []
    for word in raw_target.split():
        if word in _TARGET_STOP_WORDS:
            break
        words.append(word)
        if len(words) >= 5:
            break
    if not words:
        return None
    target = " ".join(words)
    if target in _ROW_NOUNS:
        return None

    # Recompute the span after trimming stop words.
    trimmed_end = target_start + len(target)
    return _entity(
        preprocessed,
        kind=EntityKind.COLUMN,
        start=target_start,
        end=trimmed_end,
        value=target,
        confidence=0.94,
    )


def _extract_aggregate_targets(
    preprocessed: PreprocessedQuery,
    aggregate_function: AggregateFunction | None,
) -> tuple[DetectedEntity, ...]:
    functions = [aggregate_function] if aggregate_function is not None else []
    entities: list[DetectedEntity] = []
    for function in functions:
        pattern = _AGGREGATE_CUES.get(function)
        if pattern is None:
            continue
        for match in pattern.finditer(preprocessed.normalized):
            target = _target_after(preprocessed, match.end())
            if target is not None:
                entities.append(target)
                break
    return tuple(entities)


def _extract_aggregate_filter_values(
    preprocessed: PreprocessedQuery,
    aggregate_function: AggregateFunction | None,
) -> tuple[tuple[DetectedEntity, ...], tuple[str, ...]]:
    """Keep prepositional values after an aggregate target as evidence.

    A phrase such as ``"total revenue for Bangalore in January"`` names the
    aggregate column but leaves the filter columns to workbook-aware
    resolution. The values are emitted; no column is invented here.
    """

    if aggregate_function is None:
        return (), ()
    pattern = _AGGREGATE_CUES.get(aggregate_function)
    if pattern is None:
        return (), ()

    text = preprocessed.normalized
    entities: list[DetectedEntity] = []
    occupied: list[tuple[int, int]] = []
    for match in pattern.finditer(text):
        target = _target_after(preprocessed, match.end())
        if target is None or target.span_end is None:
            continue
        target_end = target.span_end
        for clause in _AGGREGATE_VALUE_CLAUSE.finditer(text, target_end):
            matched = clause.group("value")
            value, is_sheet_reference = _clean_aggregate_value(matched)
            if value is None or is_sheet_reference:
                continue
            relative = matched.casefold().find(value.casefold())
            if relative < 0:
                continue
            start = clause.start("value") + relative
            end = start + len(value)
            if _overlaps_any(start, end, occupied):
                continue
            occupied.append((start, end))
            raw_value = preprocessed.original_text(start, end) or value
            entities.append(
                _entity(
                    preprocessed,
                    kind=EntityKind.VALUE,
                    start=start,
                    end=end,
                    value=raw_value,
                    confidence=0.9,
                )
            )
            # A coordinated list ("Bangalore and Mumbai", "Ananya Rao, Tara
            # Singh") is one value list anchored to the same column. Keep each
            # literal as evidence; the planner collapses them into one
            # membership predicate once the column is bound.
            cursor = clause.start("value") + len(matched)
            while True:
                continuation = _AGGREGATE_VALUE_CONTINUATION.match(text, cursor)
                if continuation is None:
                    break
                next_value, next_is_sheet = _clean_aggregate_value(
                    continuation.group("value")
                )
                if next_value is None or next_is_sheet:
                    break
                first_word = next_value.split()[0].casefold()
                if first_word in _AGGREGATE_VALUE_CONTINUATION_REJECT:
                    break
                tail = text[continuation.end() :].lstrip()
                if _AGGREGATE_VALUE_PREDICATE.match(tail):
                    # "and Month is January" starts a new predicate clause; it
                    # is not a second value for the aggregate target.
                    break
                relative = continuation.group("value").casefold().find(
                    next_value.casefold()
                )
                if relative < 0:
                    break
                next_start = continuation.start("value") + relative
                next_end = next_start + len(next_value)
                if _overlaps_any(next_start, next_end, occupied):
                    break
                occupied.append((next_start, next_end))
                next_raw = (
                    preprocessed.original_text(next_start, next_end) or next_value
                )
                entities.append(
                    _entity(
                        preprocessed,
                        kind=EntityKind.VALUE,
                        start=next_start,
                        end=next_end,
                        value=next_raw,
                        confidence=0.9,
                    )
                )
                cursor = continuation.end()
        break

    if not entities:
        return (), ()
    warning = (
        "value-filter-evidence: prepositional values after an aggregate "
        "target require workbook-aware binding; no column was invented."
    )
    return tuple(entities), (warning,)


def _overlaps_any(
    start: int,
    end: int,
    spans: list[tuple[int, int]],
) -> bool:
    return any(
        start < other_end and other_start < end
        for other_start, other_end in spans
    )


def _clean_sheet_capture(
    captured: str,
) -> tuple[str, int, int] | None:
    """Trim a sheet-name capture and return its name plus relative span.

    Pattern 2 can capture preceding clause text (``"salary in the employees"``
    before ``"sheet"``). Only the segment after the last boundary word is the
    sheet name, and trailing filler words are dropped.
    """

    words = list(re.finditer(r"[a-z0-9][a-z0-9_&.-]*", captured))
    if not words:
        return None

    boundary_indexes = [
        index
        for index, word in enumerate(words)
        if word.group(0) in _SHEET_BOUNDARIES
    ]
    start_index = boundary_indexes[-1] + 1 if boundary_indexes else 0
    if start_index >= len(words):
        return None

    kept = words[start_index : start_index + 4]
    while kept and kept[-1].group(0) in _SHEET_TRAILING_STOP:
        kept.pop()
    if not kept:
        return None

    start = kept[0].start()
    end = kept[-1].end()
    return captured[start:end], start, end


def _extract_sheets(preprocessed: PreprocessedQuery) -> tuple[DetectedEntity, ...]:
    entities: list[DetectedEntity] = []
    occupied: list[tuple[int, int]] = []
    for pattern in _SHEET_PATTERNS:
        for match in pattern.finditer(preprocessed.normalized):
            cleaned = _clean_sheet_capture(match.group("sheet"))
            if cleaned is None:
                continue
            sheet, relative_start, relative_end = cleaned
            start = match.start("sheet") + relative_start
            end = match.start("sheet") + relative_end
            if _overlaps_any(start, end, occupied):
                continue
            occupied.append((start, end))
            entities.append(
                _entity(
                    preprocessed,
                    kind=EntityKind.SHEET,
                    start=start,
                    end=end,
                    value=sheet,
                    confidence=0.95,
                )
            )
    return tuple(entities)


def _clean_aggregate_value(text: str) -> tuple[str | None, bool]:
    """Return the literal part of a prepositional clause and its stop reason."""

    words = text.replace("_", " ").split()
    kept: list[str] = []
    for word in words:
        token = word.strip(".,;:!?")
        folded = token.casefold()
        if folded in {"sheet", "sheets", "worksheet", "worksheets", "tab", "tabs", "workbook"}:
            return None, True
        if folded in _AGGREGATE_VALUE_STOP:
            if kept:
                break
            continue
        kept.append(token)
        if len(kept) >= 4:
            break
    if not kept:
        return None, False
    return " ".join(kept), False


def _sort_direction(text: str) -> tuple[SortDirection | None, str]:
    match = _DIRECTION_WORDS.search(text)
    if match is None:
        return None, text.strip()
    direction_text = match.group("direction").casefold()
    if direction_text.startswith(("desc", "z to a", "highest first", "largest first", "highest to lowest")):
        direction = SortDirection.DESCENDING
    else:
        direction = SortDirection.ASCENDING
    remainder = (text[: match.start()] + " " + text[match.end() :]).strip()
    return direction, remainder


def _clean_sort_field(text: str) -> str | None:
    words = text.strip(" ,.;:").split()
    while words and words[0] in {"the", "by", "on", "of", "for", "in"}:
        words.pop(0)
    while words and words[-1] in {
        "the",
        "column",
        "field",
        "first",
        "in",
        "order",
        "ordered",
        "sort",
        "sorted",
        "by",
        "direction",
        "descending",
        "ascending",
        "desc",
        "asc",
    }:
        words.pop()
    if not words:
        return None
    field = " ".join(words)
    if field in _ROW_NOUNS or len(words) > 5:
        return None
    return field


def _sort_entity(
    preprocessed: PreprocessedQuery,
    field_text: str,
    *,
    search_start: int = 0,
) -> DetectedEntity | None:
    if not field_text:
        return None
    start = preprocessed.normalized.find(field_text.casefold(), search_start)
    if start < 0:
        start = preprocessed.normalized.find(field_text.casefold())
    if start < 0:
        return None
    return _entity(
        preprocessed,
        kind=EntityKind.COLUMN,
        start=start,
        end=start + len(field_text),
        value=field_text,
        confidence=0.93,
    )


def _extract_sorts(
    preprocessed: PreprocessedQuery,
    intent: Intent,
) -> tuple[tuple[SortSpec, ...], tuple[DetectedEntity, ...], SuperlativeKind | None]:
    if intent is Intent.SCHEMA_QUERY:
        return (), (), None

    text = preprocessed.normalized
    sorts: list[SortSpec] = []
    entities: list[DetectedEntity] = []
    superlative: SuperlativeKind | None = None
    limit: int | None = None
    limit_direction: SortDirection | None = None

    sort_by = _SORT_BY.search(text)
    if sort_by is not None:
        keys_text = sort_by.group("keys")
        keys_start = sort_by.start("keys")
        for key in re.split(r"\s*(?:,|\bthen\b|\band\b)\s*", keys_text):
            if not key:
                continue
            direction, remainder = _sort_direction(key)
            field_text = _clean_sort_field(remainder)
            if field_text is None:
                continue
            field_entity = _sort_entity(
                preprocessed,
                field_text,
                search_start=keys_start,
            )
            if field_entity is not None:
                entities.append(field_entity)
            sorts.append(
                SortSpec(
                    field=field_entity,
                    direction=direction or SortDirection.ASCENDING,
                )
            )

    for match in _TOP_LIMIT.finditer(text):
        parsed_limit = parse_count(match.group("count"))
        if parsed_limit is None:
            continue
        limit = parsed_limit
        kind = match.group("kind").casefold()
        limit_direction = (
            SortDirection.DESCENDING
            if kind in {"top", "last"}
            else SortDirection.ASCENDING
        )
        explicit_direction, remainder = _sort_direction(match.group("field") or "")
        field_text = _clean_sort_field(remainder)
        field_entity = (
            _sort_entity(preprocessed, field_text, search_start=match.start())
            if field_text
            else None
        )
        if field_entity is not None:
            entities.append(field_entity)
        if not sorts:
            sorts.append(
                SortSpec(
                    field=field_entity,
                    direction=explicit_direction or limit_direction,
                    limit=limit,
                )
            )
        break

    if intent is not Intent.AGGREGATE:
        # "maximum salary" is an aggregate, not a request to select the row
        # with the largest salary. Row selection is recognised only when the
        # query contains a row noun ("employees with the highest salary").
        for pattern in (_SUPERLATIVE_ROW, _SUPERLATIVE_COLUMN):
            match = pattern.search(text)
            if match is None:
                continue
            field_text = _clean_sort_field(match.group("field") or "")
            if field_text is None:
                continue
            sup = match.group("sup").casefold()
            direction = (
                SortDirection.DESCENDING
                if sup in {"highest", "largest", "greatest", "maximum"}
                else SortDirection.ASCENDING
            )
            superlative = (
                SuperlativeKind.HIGHEST
                if direction is SortDirection.DESCENDING
                else SuperlativeKind.LOWEST
            )
            row_limit = 1
            count_match = _EXPLICIT_ROW_COUNT.search(text)
            if count_match is not None:
                explicit_count = parse_count(count_match.group("count"))
                if explicit_count is not None and explicit_count >= 1:
                    row_limit = explicit_count
            if not sorts:
                field_entity = _sort_entity(
                    preprocessed,
                    field_text,
                    search_start=match.start(),
                )
                if field_entity is not None:
                    entities.append(field_entity)
                sorts.append(
                    SortSpec(
                        field=field_entity,
                        direction=direction,
                        limit=row_limit,
                    )
                )
            break

    if not sorts:
        # Direction-only sort, e.g. "sum salary sorted descending". The sort
        # key is the aggregate output, so field stays None for the planner.
        direction, _ = _sort_direction(text)
        if direction is not None:
            sorts.append(SortSpec(direction=direction))

    if limit is not None and sorts:
        sorts[-1] = sorts[-1].model_copy(update={"limit": limit})
    elif limit is not None and limit_direction is not None:
        sorts.append(SortSpec(direction=limit_direction, limit=limit))

    return tuple(sorts), tuple(entities), superlative


def _extract_comparison(
    preprocessed: PreprocessedQuery,
) -> ComparisonSpec | None:
    text = preprocessed.normalized
    match = _AGGREGATE_COMPARISON.search(text) or _BARE_AGGREGATE_COMPARISON.search(text)
    if match is None:
        return None

    op_text = match.group("op").casefold()
    operator = (
        ComparisonOperator.GT
        if op_text in {"more", "greater", "higher", "over", "above"}
        else ComparisonOperator.LT
    )
    agg_text = match.group("agg").casefold()
    aggregate = {
        "average": AggregateFunction.AVERAGE,
        "mean": AggregateFunction.AVERAGE,
        "total": AggregateFunction.SUM,
        "sum": AggregateFunction.SUM,
        "minimum": AggregateFunction.MIN,
        "min": AggregateFunction.MIN,
        "maximum": AggregateFunction.MAX,
        "max": AggregateFunction.MAX,
    }[agg_text]
    return ComparisonSpec(
        operator=operator,
        reference_kind=ReferenceKind.AGGREGATE,
        reference_aggregate=aggregate,
    )


def _dedupe_entities(
    entities: list[DetectedEntity],
) -> tuple[DetectedEntity, ...]:
    seen: set[tuple[object, ...]] = set()
    output: list[DetectedEntity] = []
    for entity in entities:
        key = (
            entity.kind,
            entity.raw_text.casefold(),
            entity.value,
            entity.span_start,
            entity.span_end,
        )
        if key in seen:
            continue
        seen.add(key)
        output.append(entity)
    return tuple(output)


def extract_profile_evidence(preprocessed: PreprocessedQuery) -> ProfileSpec | None:
    """Return the person/entity name a profile cue refers to.

    The target remains a literal value. No column or sheet is inferred here;
    the plan-layer chooses a name-like search column and the evaluator searches
    every worksheet. Trailing clause words are trimmed so "details of Tara in
    HR" profiles "Tara" instead of inventing a multi-word column.
    """

    text = preprocessed.normalized
    for match in _PROFILE_CUE.finditer(text):
        raw_target = match.group("target")
        words = raw_target.split()
        kept: list[str] = []
        for word in words:
            token = word.strip(".,;:!?\"'")
            if not token or token.casefold() in _PROFILE_TARGET_STOP:
                break
            kept.append(token)
            if len(kept) >= 4:
                break
        if not kept:
            continue
        target = " ".join(kept)
        start = match.start("target")
        end = start + len(target)
        original = preprocessed.original_text(start, end) or target
        cleaned = original.strip(" .,;:!?")
        if not cleaned:
            continue
        return ProfileSpec(target=cleaned)
    return None


def extract_entities(
    preprocessed: PreprocessedQuery,
    *,
    intent: Intent,
    aggregate_function: AggregateFunction | None,
    negation: NegationAnalysis,
    conditions: ConditionParseResult,
) -> EntityExtraction:
    """Collect entity, sort and modifier evidence for a query."""

    entities: list[DetectedEntity] = []
    warnings: list[str] = []

    if aggregate_function is not None:
        entities.append(
            DetectedEntity(
                kind=EntityKind.FUNCTION,
                raw_text=aggregate_function.value,
                value=aggregate_function.value,
                confidence=1.0,
                source=EntitySource.RULE,
                span_start=None,
                span_end=None,
            )
        )

    entities.extend(conditions.field_entities)
    entities.extend(conditions.value_entities)
    entities.extend(_extract_aggregate_targets(preprocessed, aggregate_function))
    aggregate_values, aggregate_value_warnings = _extract_aggregate_filter_values(
        preprocessed, aggregate_function
    )
    entities.extend(aggregate_values)
    warnings.extend(aggregate_value_warnings)
    entities.extend(_extract_sheets(preprocessed))

    sorts, sort_entities, superlative = _extract_sorts(preprocessed, intent)
    entities.extend(sort_entities)

    comparison = _extract_comparison(preprocessed)
    if comparison is not None:
        warnings.append(
            "aggregate-comparison: the comparison references an aggregate; "
            "the planner must bind it to the aggregate output, not to a literal."
        )

    negated = negation.operation_negated
    modifiers = ModifierSpec(
        negated=negated,
        negation_scope=NegationScope.OPERATION if negated else None,
        superlative=superlative,
        comparison=comparison,
    )
    if negated:
        warnings.append(
            "operation-negated: the user negated the requested operation; it "
            "must not be executed without explicit confirmation."
        )

    if conditions.negated_expression and not conditions.has_conditions:
        warnings.append(
            "negation-without-predicate: a negated filter phrase does not name "
            "a column; workbook-aware resolution is required."
        )

    return EntityExtraction(
        entities=_dedupe_entities(entities),
        sorts=sorts,
        modifiers=modifiers,
        warnings=tuple(warnings),
    )
