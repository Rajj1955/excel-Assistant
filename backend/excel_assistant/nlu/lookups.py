"""Pure, rules-based evidence extraction for exact-match lookups.

This module never opens a workbook and never decides a physical column or
sheet. It only turns the user's sentence into an unresolved
:class:`~excel_assistant.schemas.nlu.LookupSpec` for the planner. Ambiguous or
unsafe evidence is withheld and reported as a warning instead of being
silently resolved.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Final

from excel_assistant.nlu.preprocessing import PreprocessedQuery
from excel_assistant.nlu.values import parse_iso_date, parse_scalar, strip_value_punctuation, unquote
from excel_assistant.schemas.nlu import (
    DetectedEntity,
    EntityKind,
    EntitySource,
    LookupMethod,
    LookupSpec,
    ScalarLiteral,
)

_FIELD_TOKEN: Final[str] = r"[a-z][a-z0-9]*(?:[ _&/-][a-z0-9]+){0,5}"

_EXPLICIT_METHOD_PATTERNS: Final[
    tuple[tuple[LookupMethod, re.Pattern[str]], ...]
] = (
    (LookupMethod.VLOOKUP, re.compile(r"\bvlookup\b", re.IGNORECASE)),
    (LookupMethod.XLOOKUP, re.compile(r"\bxlookup\b", re.IGNORECASE)),
    (
        LookupMethod.INDEX_MATCH,
        re.compile(r"\bindex\s*[- ]?match\b", re.IGNORECASE),
    ),
)

_GENERIC_METHOD_PATTERN: Final[re.Pattern[str]] = re.compile(
    r"\b(?:look\s+up|lookup|match)\b", re.IGNORECASE
)

_APPROXIMATE_PATTERN: Final[re.Pattern[str]] = re.compile(
    r"\b(?:approx(?:imate)?(?:ly)?|fuzzy|near(?:est)?|closest|roughly|about)\b",
    re.IGNORECASE,
)

_FIELD_AFTER_METHOD_PATTERN: Final[re.Pattern[str]] = re.compile(
    rf"\b(?P<cue>vlookup|xlookup|index\s*[- ]?match|look\s+up|lookup|match)\b"
    rf"\s+(?:the\s+)?(?P<field>{_FIELD_TOKEN})",
    re.IGNORECASE,
)

_KEY_FIELD_PATTERN: Final[re.Pattern[str]] = re.compile(
    rf"\b(?:by|on|using|via|keyed\s+by|matching\s+by)\s+"
    rf"(?:the\s+)?(?P<field>{_FIELD_TOKEN})",
    re.IGNORECASE,
)

_VALUE_PATTERN: Final[re.Pattern[str]] = re.compile(
    r"(?:\b(?:for|value(?:\s+of)?|equals?|is)\s+|=\s*)"
    r"(?P<value>\"[^\"]*\"|'[^']*'|[^\s,;]+(?:\s+[^\s,;]+){0,3}?)"
    r"(?=\s+(?:for|by|in|on|from|using|via|where|with|sheet|worksheet|tab|table|$))",
    re.IGNORECASE,
)

_SHEET_WORD: Final[str] = r"[a-z0-9][a-z0-9_&.-]*"

_SHEET_NAME: Final[str] = (
    r"(?P<sheet>[\"']?" + _SHEET_WORD + r"(?:\s+" + _SHEET_WORD + r"){0,4}[\"']?)"
)

_BOUNDED_SHEET_NAME: Final[str] = (
    r"(?P<sheet>[\"']?"
    + _SHEET_WORD
    + r"(?:\s+(?!the\b|a\b|an\b|in\b|on\b|from\b|for\b|with\b|where\b|"
    r"by\b|using\b|via\b|and\b|or\b|sheet\b|worksheet\b|tab\b|table\b|"
    r"context\b|scan\b|primary\b|main\b|output\b|result\b|lookup\b|"
    r"source\b|called\b|named\b)"
    + _SHEET_WORD
    + r"){0,3}[\"']?)"
)

_EXPLICIT_SHEET_PATTERNS: Final[tuple[re.Pattern[str], ...]] = (
    re.compile(
        rf"\b(?:in|on|from)\s+(?:the\s+)?(?:sheet|worksheet|tab)\s+"
        rf"(?:called\s+|named\s+)?{_BOUNDED_SHEET_NAME}",
        re.IGNORECASE,
    ),
    re.compile(
        rf"{_BOUNDED_SHEET_NAME}\s+(?:sheet|worksheet|tab)\b",
        re.IGNORECASE,
    ),
)

_GENERIC_SHEET_PATTERN: Final[re.Pattern[str]] = re.compile(
    rf"\b(?:in|on|from)\s+(?:the\s+)?{_SHEET_NAME}",
    re.IGNORECASE,
)

# Explicit role cues let the NLU distinguish the worksheet being scanned from
# the worksheet that owns the lookup table. A single unlabelled sheet keeps its
# historical meaning: it is the lookup source.
_CONTEXT_SHEET_PATTERN: Final[re.Pattern[str]] = re.compile(
    rf"\b(?:context|scan|primary|main|output|result)\s+"
    rf"(?:sheet|worksheet|tab)\s+(?:called\s+|named\s+)?{_BOUNDED_SHEET_NAME}",
    re.IGNORECASE,
)

_SOURCE_SHEET_PATTERN: Final[re.Pattern[str]] = re.compile(
    rf"\b(?:lookup(?:\s+source)?|source)\s+"
    rf"(?:sheet|worksheet|tab)\s+(?:called\s+|named\s+)?{_BOUNDED_SHEET_NAME}",
    re.IGNORECASE,
)

_FIELD_STOP_WORDS: Final[frozenset[str]] = frozenset(
    {
        "a",
        "an",
        "and",
        "another",
        "as",
        "by",
        "for",
        "from",
        "having",
        "in",
        "into",
        "is",
        "on",
        "or",
        "sheet",
        "table",
        "tab",
        "the",
        "to",
        "using",
        "via",
        "where",
        "with",
        "worksheet",
    }
)

_FIELD_LEADING_STOP_WORDS: Final[frozenset[str]] = _FIELD_STOP_WORDS | {
    "vlookup",
    "xlookup",
    "index",
    "match",
}

_FIELD_TRAILING_STOP_WORDS: Final[frozenset[str]] = _FIELD_STOP_WORDS - {
    "and",
    "or",
}

_SHEET_STOP_WORDS: Final[frozenset[str]] = frozenset(
    {
        "a",
        "an",
        "and",
        "column",
        "columns",
        "field",
        "fields",
        "for",
        "from",
        "in",
        "on",
        "or",
        "sheet",
        "table",
        "tab",
        "the",
        "where",
        "with",
        "worksheet",
    }
)

_SHEET_LEADING_STOP_WORDS: Final[frozenset[str]] = _SHEET_STOP_WORDS

_SHEET_TRAILING_STOP_WORDS: Final[frozenset[str]] = (_SHEET_STOP_WORDS - {
    "and",
    "or",
}) | {
    "by",
    "called",
    "context",
    "lookup",
    "main",
    "named",
    "output",
    "primary",
    "result",
    "scan",
    "source",
    "using",
    "via",
}

_VALUE_PREFIX_WORDS: Final[frozenset[str]] = frozenset(
    {
        "a",
        "an",
        "customer",
        "customers",
        "employee",
        "employees",
        "entry",
        "entries",
        "id",
        "item",
        "items",
        "person",
        "people",
        "product",
        "products",
        "record",
        "records",
        "row",
        "rows",
        "staff",
        "the",
    }
)

_COMPARISON_PREFIX_PATTERN: Final[re.Pattern[str]] = re.compile(
    r"^(?:>=|<=|<>|!=|==|[><=])"
)

_ARITHMETIC_PATTERN: Final[re.Pattern[str]] = re.compile(r"[+*/^?]|-")


@dataclass(frozen=True)
class LookupParseResult:
    """Lookup evidence plus warnings raised while extracting it."""

    spec: LookupSpec
    warnings: tuple[str, ...] = ()


@dataclass(frozen=True)
class _ValueParse:
    value: ScalarLiteral = None
    unsafe: bool = False


@dataclass(frozen=True)
class _SheetParse:
    source: DetectedEntity | None = None
    context: DetectedEntity | None = None
    spans: tuple[tuple[int, int], ...] = ()
    role_spans: tuple[tuple[int, int], ...] = ()


def _trim_phrase(
    text: str,
    start: int,
    leading_stop_words: frozenset[str],
    trailing_stop_words: frozenset[str] | None = None,
) -> tuple[str, int, int]:
    """Trim a normalized phrase at the first scope boundary."""

    trailing = trailing_stop_words if trailing_stop_words is not None else leading_stop_words
    words = text.split()
    kept: list[str] = []
    leading_removed = 0
    for word in words:
        if not kept and word.casefold() in leading_stop_words:
            leading_removed += len(word) + 1
            continue
        if word.casefold() in trailing:
            break
        kept.append(word)

    if not kept:
        return "", start + leading_removed, start + leading_removed
    phrase = " ".join(kept)
    phrase_start = start + leading_removed
    return phrase, phrase_start, phrase_start + len(phrase)


def _entity(
    preprocessed: PreprocessedQuery,
    *,
    kind: EntityKind,
    start: int,
    end: int,
    value: str,
    confidence: float,
    strip_quotes: bool = False,
) -> DetectedEntity | None:
    if start >= end:
        return None
    raw_text = preprocessed.original_text(start, end).strip()
    if not raw_text:
        raw_text = preprocessed.normalized[start:end].strip()
    if strip_quotes:
        raw_text = raw_text.strip("\"'")
    if not raw_text:
        return None
    return DetectedEntity(
        kind=kind,
        raw_text=raw_text,
        value=value,
        confidence=confidence,
        source=EntitySource.RULE,
        span_start=start,
        span_end=end,
    )


def _overlaps(start: int, end: int, other_start: int, other_end: int) -> bool:
    return start < other_end and other_start < end


def _distinct(values: list[str]) -> list[str]:
    seen: set[str] = set()
    output: list[str] = []
    for value in values:
        if value not in seen:
            seen.add(value)
            output.append(value)
    return output


def _sheet_value(text: str) -> str:
    quoted = unquote(text.strip())
    body = quoted if quoted is not None else text
    return strip_value_punctuation(body).casefold()


def _is_unsafe_value(text: str) -> bool:
    candidate = text.strip()
    if not candidate:
        return False
    quoted = unquote(candidate)
    body = quoted if quoted is not None else candidate
    if not body:
        return False
    if parse_iso_date(body) is not None:
        return False
    if _COMPARISON_PREFIX_PATTERN.match(body) is not None:
        return True
    arithmetic_body = body[1:] if body[0] in "+-" else body
    return _ARITHMETIC_PATTERN.search(arithmetic_body) is not None


def _parse_value_phrase(text: str) -> _ValueParse:
    """Parse one lookup value without guessing a workbook convention."""

    quoted = unquote(text.strip())
    body = quoted if quoted is not None else strip_value_punctuation(text)
    if not body:
        return _ValueParse(value="" if quoted is not None else None)

    if _is_unsafe_value(body):
        return _ValueParse(unsafe=True)

    # Quoting is the user's explicit type declaration: `"101"` is text, not
    # the number 101. This keeps exact matching type-aware downstream.
    if quoted is not None:
        return _ValueParse(value=body)

    tokens = body.split()
    while tokens and tokens[0].casefold() in _VALUE_PREFIX_WORDS:
        tokens.pop(0)
    if not tokens:
        return _ValueParse()

    # A trailing numeric/date/bool token wins over the row noun that often
    # precedes it ("for employee 101"). Text values keep their original case.
    for token in reversed(tokens):
        parsed = parse_scalar(token)
        if isinstance(parsed, (int, float, bool)) or parse_iso_date(token) is not None:
            return _ValueParse(value=parsed)
    return _ValueParse(value=parse_scalar(" ".join(tokens)))


def _has_multiple_items(phrase: str) -> bool:
    return len(re.split(r"\s+(?:and|or)\s+", phrase.strip(), flags=re.IGNORECASE)) > 1


def _looks_like_field(phrase: str) -> bool:
    if not phrase:
        return False
    parsed = parse_scalar(phrase)
    if isinstance(parsed, (int, float, bool)) or parse_iso_date(phrase) is not None:
        return False
    return True


def _detect_mode(normalized: str, warnings: list[str]) -> LookupMethod | None:
    methods: list[LookupMethod] = []
    for method, pattern in _EXPLICIT_METHOD_PATTERNS:
        if pattern.search(normalized) is not None:
            methods.append(method)

    distinct = _distinct([method.value for method in methods])
    if len(distinct) > 1:
        warnings.append(
            "ambiguous-lookup-evidence: multiple distinct lookup methods were "
            "requested; no method was selected."
        )
        return None
    if distinct:
        return LookupMethod(distinct[0])

    if _GENERIC_METHOD_PATTERN.search(normalized) is not None:
        warnings.append(
            "missing-lookup-method: the lookup method must be stated explicitly "
            "(vlookup, xlookup or index match)."
        )
    return None


def _detect_return_field(
    preprocessed: PreprocessedQuery,
    warnings: list[str],
    sheet_spans: list[tuple[int, int]] | None = None,
) -> DetectedEntity | None:
    candidates: list[DetectedEntity] = []
    for match in _FIELD_AFTER_METHOD_PATTERN.finditer(preprocessed.normalized):
        phrase, start, end = _trim_phrase(
            match.group("field"),
            match.start("field"),
            _FIELD_LEADING_STOP_WORDS,
            _FIELD_TRAILING_STOP_WORDS,
        )
        if (
            not phrase
            or not _looks_like_field(phrase)
            or any(
                _overlaps(start, end, sheet_start, sheet_end)
                for sheet_start, sheet_end in (sheet_spans or ())
            )
        ):
            continue
        if _has_multiple_items(phrase):
            warnings.append(
                "ambiguous-lookup-evidence: multiple return fields were "
                "requested; no return field was selected."
            )
            return None
        entity = _entity(
            preprocessed,
            kind=EntityKind.COLUMN,
            start=start,
            end=end,
            value=phrase.casefold(),
            confidence=0.92,
        )
        if entity is not None:
            candidates.append(entity)

    distinct = _distinct(
        [entity.value for entity in candidates if isinstance(entity.value, str)]
    )
    if len(distinct) > 1:
        warnings.append(
            "ambiguous-lookup-evidence: multiple return fields were "
            "requested; no return field was selected."
        )
        return None
    return candidates[0] if candidates else None


def _detect_key_field(
    preprocessed: PreprocessedQuery,
    sheet_spans: list[tuple[int, int]],
    warnings: list[str],
) -> DetectedEntity | None:
    candidates: list[DetectedEntity] = []
    for match in _KEY_FIELD_PATTERN.finditer(preprocessed.normalized):
        phrase, start, end = _trim_phrase(
            match.group("field"),
            match.start("field"),
            _FIELD_LEADING_STOP_WORDS,
            _FIELD_TRAILING_STOP_WORDS,
        )
        if (
            not phrase
            or not _looks_like_field(phrase)
            or any(
                _overlaps(start, end, sheet_start, sheet_end)
                for sheet_start, sheet_end in sheet_spans
            )
        ):
            continue
        if _has_multiple_items(phrase):
            warnings.append(
                "ambiguous-lookup-evidence: multiple key fields were "
                "requested; no key field was selected."
            )
            return None
        entity = _entity(
            preprocessed,
            kind=EntityKind.COLUMN,
            start=start,
            end=end,
            value=phrase.casefold(),
            confidence=0.92,
        )
        if entity is not None:
            candidates.append(entity)

    distinct = _distinct(
        [entity.value for entity in candidates if isinstance(entity.value, str)]
    )
    if len(distinct) > 1:
        warnings.append(
            "ambiguous-lookup-evidence: multiple key fields were "
            "requested; no key field was selected."
        )
        return None
    return candidates[0] if candidates else None


def _detect_sheet(
    preprocessed: PreprocessedQuery,
    warnings: list[str],
) -> _SheetParse:
    source_candidates: list[DetectedEntity] = []
    context_candidates: list[DetectedEntity] = []
    unlabelled: list[DetectedEntity] = []
    all_spans: list[tuple[int, int]] = []
    role_spans: list[tuple[int, int]] = []

    def ambiguous() -> _SheetParse:
        if not any(
            warning.startswith(
                "ambiguous-lookup-evidence: multiple worksheets"
            )
            for warning in warnings
        ):
            warnings.append(
                "ambiguous-lookup-evidence: multiple worksheets were "
                "requested; no worksheet was selected."
            )
        return _SheetParse(spans=tuple(all_spans), role_spans=tuple(role_spans))

    def collect_role(
        pattern: re.Pattern[str],
        target: list[DetectedEntity],
        confidence: float,
    ) -> bool:
        for match in pattern.finditer(preprocessed.normalized):
            phrase, start, end = _trim_phrase(
                match.group("sheet"),
                match.start("sheet"),
                _SHEET_LEADING_STOP_WORDS,
                _SHEET_TRAILING_STOP_WORDS,
            )
            if not phrase:
                continue
            if _has_multiple_items(phrase):
                ambiguous()
                return False
            entity = _entity(
                preprocessed,
                kind=EntityKind.SHEET,
                start=start,
                end=end,
                value=_sheet_value(phrase),
                confidence=confidence,
                strip_quotes=True,
            )
            if entity is not None:
                target.append(entity)
                all_spans.append((start, end))
                role_spans.append((match.start(), match.end()))
        return True

    if not collect_role(_SOURCE_SHEET_PATTERN, source_candidates, 0.96):
        return _SheetParse(spans=tuple(all_spans), role_spans=tuple(role_spans))
    if not collect_role(_CONTEXT_SHEET_PATTERN, context_candidates, 0.96):
        return _SheetParse(spans=tuple(all_spans), role_spans=tuple(role_spans))

    for pattern in _EXPLICIT_SHEET_PATTERNS:
        for match in pattern.finditer(preprocessed.normalized):
            phrase, start, end = _trim_phrase(
                match.group("sheet"),
                match.start("sheet"),
                _SHEET_LEADING_STOP_WORDS,
                _SHEET_TRAILING_STOP_WORDS,
            )
            if not phrase or any(
                _overlaps(start, end, used_start, used_end)
                for used_start, used_end in (*all_spans, *role_spans)
            ):
                continue
            if _has_multiple_items(phrase):
                return ambiguous()
            entity = _entity(
                preprocessed,
                kind=EntityKind.SHEET,
                start=start,
                end=end,
                value=_sheet_value(phrase),
                confidence=0.94,
                strip_quotes=True,
            )
            if entity is not None:
                unlabelled.append(entity)
                all_spans.append((start, end))

    for match in _GENERIC_SHEET_PATTERN.finditer(preprocessed.normalized):
        phrase, start, end = _trim_phrase(
            match.group("sheet"),
            match.start("sheet"),
            _SHEET_LEADING_STOP_WORDS,
            _SHEET_TRAILING_STOP_WORDS,
        )
        if not phrase or any(
            _overlaps(start, end, used_start, used_end)
            for used_start, used_end in (*all_spans, *role_spans)
        ):
            continue
        if _has_multiple_items(phrase):
            return ambiguous()
        entity = _entity(
            preprocessed,
            kind=EntityKind.SHEET,
            start=start,
            end=end,
            value=_sheet_value(phrase),
            confidence=0.88,
            strip_quotes=True,
        )
        if entity is not None:
            unlabelled.append(entity)
            all_spans.append((start, end))

    def distinct_values(items: list[DetectedEntity]) -> list[str]:
        return _distinct(
            [item.value for item in items if isinstance(item.value, str)]
        )

    if len(distinct_values(source_candidates)) > 1:
        return ambiguous()
    if len(distinct_values(context_candidates)) > 1:
        return ambiguous()

    source = source_candidates[0] if source_candidates else None
    context = context_candidates[0] if context_candidates else None

    if source is not None and context is not None:
        if unlabelled:
            return ambiguous()
    elif source is not None:
        if len(unlabelled) == 1:
            context = unlabelled[0]
        elif unlabelled:
            return ambiguous()
    elif context is not None:
        if len(unlabelled) == 1:
            source = unlabelled[0]
        elif unlabelled:
            return ambiguous()
    else:
        if len(unlabelled) == 1:
            source = unlabelled[0]
        elif unlabelled:
            return ambiguous()

    if (
        source is not None
        and context is not None
        and isinstance(source.value, str)
        and isinstance(context.value, str)
        and source.value.casefold() == context.value.casefold()
    ):
        context = None
    return _SheetParse(
        source=source,
        context=context,
        spans=tuple(all_spans),
        role_spans=tuple(role_spans),
    )


def _detect_value(preprocessed: PreprocessedQuery, warnings: list[str]) -> ScalarLiteral:
    parsed_values: list[ScalarLiteral] = []
    unsafe = False
    ambiguous = False
    explicit_empty = False

    for match in _VALUE_PATTERN.finditer(preprocessed.normalized):
        phrase, start, _ = _trim_phrase(
            match.group("value"),
            match.start("value"),
            _FIELD_LEADING_STOP_WORDS,
            _FIELD_TRAILING_STOP_WORDS,
        )
        if not phrase:
            continue
        if _has_multiple_items(phrase):
            ambiguous = True
            continue
        raw_value = preprocessed.original_text(start, start + len(phrase))
        parsed = _parse_value_phrase(raw_value or phrase)
        if parsed.unsafe:
            unsafe = True
            continue
        if parsed.value == "" and unquote(raw_value.strip()) == "":
            explicit_empty = True
        if parsed.value is not None:
            parsed_values.append(parsed.value)

    distinct_values = _distinct([repr(value) for value in parsed_values])
    if ambiguous or len(distinct_values) > 1:
        warnings.append(
            "ambiguous-lookup-evidence: multiple lookup values were "
            "requested; no lookup value was selected."
        )
        return None
    if unsafe:
        warnings.append(
            "unsupported-lookup-value: operators, wildcards and expressions "
            "are not valid exact-match lookup values."
        )
        return None
    if explicit_empty and not parsed_values:
        return ""
    return parsed_values[0] if parsed_values else None


def parse_lookup_evidence(preprocessed: PreprocessedQuery) -> LookupParseResult:
    """Extract conservative lookup evidence from an already parsed query."""

    warnings: list[str] = []
    mode = _detect_mode(preprocessed.normalized, warnings)
    sheets = _detect_sheet(preprocessed, warnings)
    sheet_spans = list(sheets.spans)
    blocked_spans = sheet_spans + list(sheets.role_spans)
    return_field = _detect_return_field(preprocessed, warnings, blocked_spans)
    key_field = _detect_key_field(preprocessed, sheet_spans, warnings)
    lookup_value = _detect_value(preprocessed, warnings)

    approximate = _APPROXIMATE_PATTERN.search(preprocessed.normalized) is not None
    if approximate:
        warnings.append(
            "unsupported-lookup-approximate: only exact-match lookups are "
            "supported; approximate lookup was requested."
        )

    ambiguous = any(
        warning.startswith("ambiguous-lookup-evidence:") for warning in warnings
    )
    if not ambiguous and mode is None and not any(
        warning.startswith("missing-lookup-method:") for warning in warnings
    ):
        warnings.append(
            "missing-lookup-method: the lookup method must be stated explicitly "
            "(vlookup, xlookup or index match)."
        )
    if lookup_value is None and not any(
        warning.startswith(("ambiguous-lookup-evidence:", "unsupported-lookup-value:"))
        for warning in warnings
    ):
        warnings.append("missing-lookup-value: no lookup value was supplied.")
    if key_field is None and not ambiguous:
        warnings.append(
            "missing-lookup-key: no lookup key field could be identified."
        )
    if return_field is None and not ambiguous:
        warnings.append(
            "missing-lookup-return-field: no return field could be identified."
        )

    spec = LookupSpec(
        mode=mode,
        lookup_value=lookup_value,
        lookup_field=key_field,
        return_field=return_field,
        sheet=sheets.source,
        context_sheet=sheets.context,
        approximate=approximate,
        warnings=tuple(warnings),
    )
    return LookupParseResult(spec=spec, warnings=tuple(warnings))
