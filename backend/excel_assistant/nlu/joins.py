"""Pure, rules-based evidence extraction for exact cross-sheet joins.

This module never opens a workbook and never binds a physical sheet or column.
It converts an explicit join request into unresolved
:class:`~excel_assistant.schemas.nlu.JoinSpec` evidence. Any missing, unsafe or
ambiguous parameter is withheld as a warning instead of being downgraded to a
lookup, a different join type or an implicit projection.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Final

from excel_assistant.nlu.lookups import (
    _entity,
    _has_multiple_items,
    _looks_like_field,
    _overlaps,
    _trim_phrase,
    _sheet_value,
    _FIELD_LEADING_STOP_WORDS,
    _FIELD_STOP_WORDS,
    _FIELD_TOKEN,
    _SHEET_LEADING_STOP_WORDS,
    _SHEET_TRAILING_STOP_WORDS,
)
from excel_assistant.nlu.preprocessing import PreprocessedQuery
from excel_assistant.schemas.nlu import (
    DetectedEntity,
    EntityKind,
    JoinKind,
    JoinProjectionSpec,
    JoinSpec,
)

# Join key/projection phrases may carry an explicit ``left.``/``right.``
# qualifier. A dot is therefore accepted here and stripped by ``_field_entity``
# before the workbook-aware resolver sees the field.
_JOIN_FIELD_TOKEN: Final[str] = r"[a-z][a-z0-9]*(?:[ _&/.-][a-z0-9]+){0,5}"
_SHEET_WORD: Final[str] = r"[a-z0-9][a-z0-9_&.-]*"

# A bounded sheet phrase cannot swallow the cues that introduce the next
# clause. It is intentionally local to joins so lookup evidence stays unchanged.
_SHEET_CUE_STOP_WORDS: Final[str] = (
    r"a\b|an\b|and\b|as\b|by\b|called\b|context\b|for\b|from\b|in\b|"
    r"into\b|join\b|left\b|main\b|named\b|on\b|or\b|output\b|primary\b|"
    r"result\b|right\b|scan\b|select\b|sheet\b|show\b|source\b|table\b|"
    r"tab\b|the\b|to\b|using\b|via\b|where\b|with\b|worksheet\b"
)
_SHEET_PHRASE: Final[str] = (
    r"[\"']?"
    + _SHEET_WORD
    + r"(?:\s+(?!"
    + _SHEET_CUE_STOP_WORDS
    + r")"
    + _SHEET_WORD
    + r"){0,3}[\"']?"
)


def _named_sheet_pattern(name: str, cues: str) -> re.Pattern[str]:
    return re.compile(
        rf"\b(?:{cues})\s+(?:sheet|worksheet|tab)\s+(?:called\s+|named\s+)?"
        rf"(?P<{name}>{_SHEET_PHRASE})",
        re.IGNORECASE,
    )


_LEFT_SHEET_PATTERN: Final[re.Pattern[str]] = _named_sheet_pattern(
    "sheet", r"left|scan|primary|main|context"
)
_RIGHT_SHEET_PATTERN: Final[re.Pattern[str]] = _named_sheet_pattern(
    "sheet", r"right|lookup|source"
)

_SHEET_PAIR_PATTERN: Final[re.Pattern[str]] = re.compile(
    rf"\bjoin\s+(?:the\s+)?(?:sheet\s+)?(?P<left>{_SHEET_PHRASE})\s+"
    rf"(?:with|and|to)\s+(?:the\s+)?(?:sheet\s+)?(?P<right>{_SHEET_PHRASE})",
    re.IGNORECASE,
)

_JOIN_TYPE_PATTERN: Final[re.Pattern[str]] = re.compile(
    r"\b(?P<how>inner|left(?:\s+outer)?)\s+join\b", re.IGNORECASE
)
_UNSUPPORTED_JOIN_TYPE_PATTERN: Final[re.Pattern[str]] = re.compile(
    r"\b(?P<kind>right(?:\s+outer)?|full(?:\s+outer)?|cross|outer)\s+join\b",
    re.IGNORECASE,
)
_SUPPORTED_OUTER_PREFIX: Final[re.Pattern[str]] = re.compile(
    r"\b(?:left|right|full)\s+$", re.IGNORECASE
)
_APPROXIMATE_JOIN_PATTERN: Final[re.Pattern[str]] = re.compile(
    r"\b(?:approx(?:imate)?(?:ly)?|fuzzy|near(?:est)?|closest|roughly|about)\s+"
    r"(?:join|match(?:ing)?|comparison|key)\b"
    r"|\b(?:using|with|by)\s+"
    r"(?:approx(?:imate)?(?:ly)?|fuzzy|near(?:est)?|closest|roughly|about)\b"
    r"|\b(?:join|match(?:ing)?)\s+"
    r"(?:approximately|fuzzy|near(?:est)?|roughly)\b",
    re.IGNORECASE,
)


def _first_unsupported_join(normalized: str) -> re.Match[str] | None:
    """Find an unsupported join without treating LEFT OUTER JOIN as OUTER JOIN."""

    for match in _UNSUPPORTED_JOIN_TYPE_PATTERN.finditer(normalized):
        if match.group("kind").casefold() == "outer" and _SUPPORTED_OUTER_PREFIX.search(
            normalized[: match.start("kind")]
        ):
            continue
        return match
    return None

_KEY_PAIR_PATTERN: Final[re.Pattern[str]] = re.compile(
    rf"\bon\s+(?:the\s+)?(?P<left>{_JOIN_FIELD_TOKEN})\s*"
    rf"(?:=\s*|and\s+|with\s+|to\s+|using\s+)\s*(?P<right>{_JOIN_FIELD_TOKEN})",
    re.IGNORECASE,
)
_SINGLE_KEY_PATTERN: Final[re.Pattern[str]] = re.compile(
    rf"\b(?:on|using|by|keyed\s+by)\s+(?:the\s+)?(?P<key>{_JOIN_FIELD_TOKEN})",
    re.IGNORECASE,
)

_SELECT_PATTERN: Final[re.Pattern[str]] = re.compile(
    r"\b(?:select|show|"
    r"(?<!\bon )(?<!\bthe )(?<!\busing )(?<!\bby )return)\s+"
    r"(?P<fields>.+?)(?=\s+(?:from|where)\b|$)",
    re.IGNORECASE,
)
_SELECT_CUE_PATTERN: Final[re.Pattern[str]] = re.compile(
    r"\b(?:select|show|return)\b", re.IGNORECASE
)
_AS_PATTERN: Final[re.Pattern[str]] = re.compile(r"\s+as\s+", re.IGNORECASE)
_SIDE_PATTERN: Final[re.Pattern[str]] = re.compile(
    r"^(?P<side>left|right)\s*\.\s*", re.IGNORECASE
)
_ALIAS_PATTERN: Final[re.Pattern[str]] = re.compile(
    r"^[a-z_][a-z0-9_ -]*$", re.IGNORECASE
)

_JOIN_FIELD_LEADING_STOP_WORDS: Final[frozenset[str]] = _FIELD_LEADING_STOP_WORDS | {
    "join",
    "left",
    "outer",
    "right",
}
_JOIN_FIELD_TRAILING_STOP_WORDS: Final[frozenset[str]] = _FIELD_STOP_WORDS | {
    "as",
    "from",
    "join",
    "left",
    "outer",
    "right",
    "select",
    "show",
}


@dataclass(frozen=True)
class JoinParseResult:
    """Join evidence plus warnings raised while extracting it."""

    spec: JoinSpec
    warnings: tuple[str, ...] = ()


def _ambiguous(warnings: list[str], what: str) -> None:
    warning = f"ambiguous-join-evidence: multiple {what} were requested; none was selected."
    if warning not in warnings:
        warnings.append(warning)


def _field_entity(
    preprocessed: PreprocessedQuery,
    phrase: str,
    start: int,
    confidence: float = 0.92,
) -> DetectedEntity | None:
    side = _SIDE_PATTERN.match(phrase)
    if side is not None:
        phrase = phrase[side.end() :]
        start += side.end()
    clean, clean_start, _ = _trim_phrase(
        phrase,
        start,
        _JOIN_FIELD_LEADING_STOP_WORDS,
        _JOIN_FIELD_TRAILING_STOP_WORDS,
    )
    if not clean or not _looks_like_field(clean) or _has_multiple_items(clean):
        return None
    return _entity(
        preprocessed,
        kind=EntityKind.COLUMN,
        start=clean_start,
        end=clean_start + len(clean),
        value=clean.casefold(),
        confidence=confidence,
    )


def _sheet_entity(
    preprocessed: PreprocessedQuery,
    phrase: str,
    start: int,
    confidence: float,
) -> DetectedEntity | None:
    clean, clean_start, _ = _trim_phrase(
        phrase,
        start,
        _SHEET_LEADING_STOP_WORDS,
        _SHEET_TRAILING_STOP_WORDS,
    )
    if not clean or _has_multiple_items(clean):
        return None
    return _entity(
        preprocessed,
        kind=EntityKind.SHEET,
        start=clean_start,
        end=clean_start + len(clean),
        value=_sheet_value(clean),
        confidence=confidence,
        strip_quotes=True,
    )


def _detect_sheets(
    preprocessed: PreprocessedQuery,
    warnings: list[str],
) -> tuple[DetectedEntity | None, DetectedEntity | None, list[tuple[int, int]]]:
    left: list[DetectedEntity] = []
    right: list[DetectedEntity] = []
    spans: list[tuple[int, int]] = []

    def collect(
        pattern: re.Pattern[str],
        target: list[DetectedEntity],
        confidence: float,
    ) -> None:
        for match in pattern.finditer(preprocessed.normalized):
            entity = _sheet_entity(
                preprocessed,
                match.group("sheet"),
                match.start("sheet"),
                confidence,
            )
            if entity is not None and entity.span_start is not None and entity.span_end is not None:
                target.append(entity)
                spans.append((entity.span_start, entity.span_end))

    def distinct(items: list[DetectedEntity]) -> list[str]:
        seen: list[str] = []
        for item in items:
            value = item.value
            if isinstance(value, str) and value.casefold() not in {
                existing.casefold() for existing in seen
            }:
                seen.append(value)
        return seen

    collect(_LEFT_SHEET_PATTERN, left, 0.96)
    collect(_RIGHT_SHEET_PATTERN, right, 0.96)
    if len(distinct(left)) > 1:
        _ambiguous(warnings, "left worksheets")
        return None, None, spans
    if len(distinct(right)) > 1:
        _ambiguous(warnings, "right worksheets")
        return None, None, spans

    # Every ``join A with B`` clause is evidence. More than one distinct pair
    # is ambiguous; keeping only the first would silently plan the wrong join.
    pair_entities: list[tuple[DetectedEntity, DetectedEntity]] = []
    for match in _SHEET_PAIR_PATTERN.finditer(preprocessed.normalized):
        pair_left = _sheet_entity(
            preprocessed, match.group("left"), match.start("left"), 0.94
        )
        pair_right = _sheet_entity(
            preprocessed, match.group("right"), match.start("right"), 0.94
        )
        if pair_left is None or pair_right is None:
            continue
        pair_entities.append((pair_left, pair_right))
        for entity in (pair_left, pair_right):
            if entity.span_start is not None and entity.span_end is not None:
                spans.append((entity.span_start, entity.span_end))
    distinct_pairs = {
        (str(left_entity.value).casefold(), str(right_entity.value).casefold())
        for left_entity, right_entity in pair_entities
    }
    if len(distinct_pairs) > 1:
        _ambiguous(warnings, "worksheet pairs")
        return None, None, spans

    if pair_entities:
        pair_left, pair_right = pair_entities[0]
        explicit_left = {value.casefold() for value in distinct(left)}
        explicit_right = {value.casefold() for value in distinct(right)}
        if explicit_left and str(pair_left.value).casefold() not in explicit_left:
            _ambiguous(warnings, "left worksheets")
            return None, None, spans
        if explicit_right and str(pair_right.value).casefold() not in explicit_right:
            _ambiguous(warnings, "right worksheets")
            return None, None, spans
        if not left:
            left.append(pair_left)
        if not right:
            right.append(pair_right)

    left_entity = left[0] if left else None
    right_entity = right[0] if right else None
    if (
        left_entity is not None
        and right_entity is not None
        and isinstance(left_entity.value, str)
        and isinstance(right_entity.value, str)
        and left_entity.value.casefold() == right_entity.value.casefold()
    ):
        _ambiguous(warnings, "worksheets for two distinct sides")
        return None, None, spans
    return left_entity, right_entity, spans


def _detect_keys(
    preprocessed: PreprocessedQuery,
    sheet_spans: list[tuple[int, int]],
    warnings: list[str],
) -> tuple[DetectedEntity | None, DetectedEntity | None]:
    left_keys: list[DetectedEntity] = []
    right_keys: list[DetectedEntity] = []
    blocked = list(sheet_spans)

    def usable(entity: DetectedEntity | None) -> bool:
        if entity is None or entity.span_start is None or entity.span_end is None:
            return False
        return not any(
            _overlaps(entity.span_start, entity.span_end, start, end)
            for start, end in blocked
        )

    for match in _KEY_PAIR_PATTERN.finditer(preprocessed.normalized):
        left = _field_entity(
            preprocessed, match.group("left"), match.start("left")
        )
        right = _field_entity(
            preprocessed, match.group("right"), match.start("right")
        )
        if usable(left) and usable(right):
            assert left is not None and right is not None
            left_keys.append(left)
            right_keys.append(right)

    # A pair clause may use different left/right names, so single-key matches
    # are not merged into the pair values. They are still counted separately:
    # several explicit ``on`` clauses must be rejected rather than reduced to
    # whichever key happened to match first.
    single_keys: list[DetectedEntity] = []
    for match in _SINGLE_KEY_PATTERN.finditer(preprocessed.normalized):
        entity = _field_entity(
            preprocessed, match.group("key"), match.start("key")
        )
        if usable(entity):
            assert entity is not None
            single_keys.append(entity)
    if len({str(entity.value) for entity in single_keys}) > 1:
        _ambiguous(warnings, "join keys")
        return None, None

    if not left_keys:
        for entity in single_keys:
            left_keys.append(entity)
            right_keys.append(entity)

    distinct_left = [entity.value for entity in left_keys]
    distinct_right = [entity.value for entity in right_keys]
    if len(set(map(str, distinct_left))) > 1 or len(set(map(str, distinct_right))) > 1:
        _ambiguous(warnings, "join keys")
        return None, None
    return (
        left_keys[0] if left_keys else None,
        right_keys[0] if right_keys else None,
    )


def _detect_projections(
    preprocessed: PreprocessedQuery,
    warnings: list[str],
) -> tuple[JoinProjectionSpec, ...]:
    matches = tuple(_SELECT_PATTERN.finditer(preprocessed.normalized))
    if len(matches) > 1:
        _ambiguous(warnings, "projection clauses")
        return ()
    if not matches:
        return ()
    select = matches[0]
    fields_text = select.group("fields")
    if _SELECT_CUE_PATTERN.search(fields_text) is not None:
        _ambiguous(warnings, "projection clauses")
        return ()
    fields_start = select.start("fields")
    projections: list[JoinProjectionSpec] = []
    position = fields_start

    for term in fields_text.split(","):
        raw = term.strip()
        if not raw:
            continue
        found = preprocessed.normalized.find(raw, position)
        if found < 0:
            found = position
        position = found + len(raw)
        if "*" in raw:
            warnings.append(
                "unsupported-join-evidence: SELECT * is not supported; explicit "
                "projected fields are required."
            )
            return ()
        pieces = _AS_PATTERN.split(raw, maxsplit=1)
        field_text = pieces[0].strip()
        alias = pieces[1].strip() if len(pieces) > 1 else field_text
        side_match = _SIDE_PATTERN.match(field_text)
        side: str | None = None
        if side_match is not None:
            side = side_match.group("side").casefold()
            field_text = field_text[side_match.end() :].strip()
        entity = _field_entity(
            preprocessed, field_text, found + raw.find(field_text)
        )
        if entity is None:
            _ambiguous(warnings, "projection fields")
            return ()
        alias = alias.strip("\"'").casefold()
        if (
            not alias
            or _ALIAS_PATTERN.fullmatch(alias) is None
            or _SELECT_CUE_PATTERN.search(alias) is not None
        ):
            _ambiguous(warnings, "projection aliases")
            return ()
        projections.append(
            JoinProjectionSpec(
                field=entity,
                alias=alias,
                side=side,  # type: ignore[arg-type]
            )
        )

    if not projections:
        return ()
    aliases = [item.alias.casefold() for item in projections]
    if len(aliases) != len(set(aliases)):
        _ambiguous(warnings, "projection aliases")
        return ()
    return tuple(projections)


def parse_join_evidence(preprocessed: PreprocessedQuery) -> JoinParseResult:
    """Extract conservative exact-join evidence from a parsed query."""

    warnings: list[str] = []
    normalized = preprocessed.normalized

    unsupported = _first_unsupported_join(normalized)
    if unsupported is not None:
        warnings.append(
            "unsupported-join-evidence: only INNER and LEFT joins are supported; "
            f"{unsupported.group(0).casefold()!r} was requested."
        )
    approximate = _APPROXIMATE_JOIN_PATTERN.search(normalized) is not None
    if approximate:
        warnings.append(
            "unsupported-join-evidence: approximate joins are not supported; "
            "exact matching only."
        )
    how_match = _JOIN_TYPE_PATTERN.search(normalized)
    how: JoinKind | None = None
    if how_match is not None and unsupported is None and not approximate:
        raw_how = how_match.group("how").casefold()
        how = JoinKind.LEFT if raw_how.startswith("left") else JoinKind.INNER
    elif unsupported is None and not approximate:
        warnings.append(
            "missing-join-type: state INNER JOIN or LEFT JOIN explicitly; "
            "no join type was selected."
        )

    left_sheet, right_sheet, sheet_spans = _detect_sheets(preprocessed, warnings)
    left_key, right_key = _detect_keys(preprocessed, sheet_spans, warnings)
    projections = _detect_projections(preprocessed, warnings)

    if left_sheet is None and not any(
        warning.startswith("ambiguous-join-evidence:") for warning in warnings
    ):
        warnings.append("missing-join-left-sheet: no left worksheet was named.")
    if right_sheet is None and not any(
        warning.startswith("ambiguous-join-evidence:") for warning in warnings
    ):
        warnings.append("missing-join-right-sheet: no right worksheet was named.")
    if left_key is None and not any(
        warning.startswith("ambiguous-join-evidence:") for warning in warnings
    ):
        warnings.append("missing-join-left-key: no left join key was identified.")
    if right_key is None and not any(
        warning.startswith("ambiguous-join-evidence:") for warning in warnings
    ):
        warnings.append("missing-join-right-key: no right join key was identified.")
    if not projections and not any(
        warning.startswith(("ambiguous-join-evidence:", "unsupported-join-evidence:"))
        for warning in warnings
    ):
        warnings.append(
            "missing-join-projection: explicit projected fields are required."
        )

    spec = JoinSpec(
        how=how,
        left_sheet=left_sheet,
        right_sheet=right_sheet,
        left_key=left_key,
        right_key=right_key,
        projections=projections,
        warnings=tuple(warnings),
    )
    return JoinParseResult(spec=spec, warnings=tuple(warnings))
