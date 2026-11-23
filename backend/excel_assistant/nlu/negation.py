"""Negation detection with explicit scope.

Negation is not a boolean flag. The same surface cue can negate an operation
("do not sum"), a predicate ("salary is not greater than 50000") or a value
("excluding HR"). This module records the cue, its span and its scope so the
rule layer can canonicalise it:

* scalar not-equals -> ``neq``
* membership exclusion -> ``not_in``
* negated bounded predicate -> ``between`` with ``negated=True``
* negated compound -> ``ConditionGroup(negated=True)``
* negated operation -> ``ModifierSpec(negated=True, scope=operation)``

Comparison idioms such as ``no less than`` and ``not more than`` are recorded
as comparison phrases, *not* as negations, because their canonical meaning is
``gte``/``lte``. This prevents double inversion.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Final

from excel_assistant.nlu.preprocessing import PreprocessedQuery
from excel_assistant.schemas.nlu import ComparisonOperator, NegationScope

#: Longest phrases first so ``no less than`` is never reduced to ``less than``.
COMPARISON_PHRASES: Final[tuple[tuple[str, ComparisonOperator], ...]] = (
    (r"greater\s+than\s+or\s+equal\s+to", ComparisonOperator.GTE),
    (r"less\s+than\s+or\s+equal\s+to", ComparisonOperator.LTE),
    (r"no\s+less\s+than", ComparisonOperator.GTE),
    (r"not\s+less\s+than", ComparisonOperator.GTE),
    (r"no\s+more\s+than", ComparisonOperator.LTE),
    (r"not\s+more\s+than", ComparisonOperator.LTE),
    (r"no\s+greater\s+than", ComparisonOperator.LTE),
    (r"not\s+greater\s+than", ComparisonOperator.LTE),
    (r"no\s+fewer\s+than", ComparisonOperator.GTE),
    (r"not\s+fewer\s+than", ComparisonOperator.GTE),
    (r"at\s+least", ComparisonOperator.GTE),
    (r"at\s+most", ComparisonOperator.LTE),
    (r"greater\s+than", ComparisonOperator.GT),
    (r"more\s+than", ComparisonOperator.GT),
    (r"higher\s+than", ComparisonOperator.GT),
    (r"less\s+than", ComparisonOperator.LT),
    (r"fewer\s+than", ComparisonOperator.LT),
    (r"lower\s+than", ComparisonOperator.LT),
    (r"over", ComparisonOperator.GT),
    (r"under", ComparisonOperator.LT),
    (r"above", ComparisonOperator.GT),
    (r"below", ComparisonOperator.LT),
)

_COMPILED_COMPARISONS: Final[tuple[tuple[re.Pattern[str], ComparisonOperator], ...]] = tuple(
    (re.compile(rf"\b{pattern}\b"), operator)
    for pattern, operator in COMPARISON_PHRASES
)

_ACTION_VERB = (
    r"(?:sum|summari[sz]e|total|add|average|mean|count|calculate|compute|"
    r"filter|sort|order|rank|show|list|display|create|make|write|generate|"
    r"use|include|return|select|find|get|give|group|pivot|chart|plot|look\s*up|match)"
)

_COMPOUND_PATTERNS: Final[tuple[re.Pattern[str], ...]] = (
    re.compile(r"\bnot\s*\("),
    re.compile(
        rf"\b(?:do|does|did|will|would|should|could|must|can)\s+not\s+"
        rf"(?:show|include|list|return|display|select|get|find)\b"
        rf"(?=[^()]*\b(?:where|with|having|that|who|which)\b)"
    ),
    re.compile(
        rf"\bnever\s+(?:show|include|list|return|display|select|get|find)\b"
        rf"(?=[^()]*\b(?:where|with|having|that|who|which)\b)"
    ),
    re.compile(
        r"\bno\s+(?:rows?|records?|employees?|customers?|products?|items?|"
        r"entries?|people|data)\b"
        r"(?=[^()]*\b(?:with|where|having|that|who|which|earning|in)\b)"
    ),
    re.compile(
        r"\bnone\s+of\s+the\s+(?:rows?|records?|employees?|customers?|"
        r"products?|items?|entries?|people|data)\b"
    ),
    re.compile(
        r"\b(?:excluding|except(?:\s+for)?|without)\s+(?:any\s+)?"
        r"(?:rows?|records?|employees?|customers?|products?|items?|entries?|"
        r"people|data)\b(?=[^()]*\b(?:in|with|where|having|that|who|which)\b)"
    ),
    re.compile(r"\bneither\b"),
)

_OPERATION_GERUNDS: Final[str] = (
    r"(?:summing|summari[sz]ing|totaling|totalling|adding|averaging|counting|"
    r"calculating|computing|filtering|sorting|ordering|ranking|showing|listing|"
    r"displaying|creating|making|writing|generating|using|grouping|pivoting)"
)

_OPERATION_PATTERNS: Final[tuple[re.Pattern[str], ...]] = (
    re.compile(
        rf"\b(?:do|does|did|will|would|should|could|must|can)\s+not\s+"
        rf"{_ACTION_VERB}\b"
    ),
    re.compile(rf"\bnever\s+{_ACTION_VERB}\b"),
    re.compile(rf"\b(?:no\s+need\s+to|not\s+necessary\s+to)\s+{_ACTION_VERB}\b"),
    re.compile(rf"\bwithout\s+{_OPERATION_GERUNDS}\b"),
    re.compile(rf"^\s*not\s+(?:to\s+)?{_ACTION_VERB}\b"),
)

_VALUE_PATTERNS: Final[tuple[re.Pattern[str], ...]] = (
    re.compile(
        r"\b(?:excluding|except(?:\s+for)?|without|other\s+than|"
        r"apart\s+from|aside\s+from|with\s+the\s+exception\s+of)\b"
    ),
    re.compile(r"\bnot\s+(?:in|one\s+of|any\s+of)\b"),
    re.compile(r"\bnon[-\s][a-z0-9]+\b"),
)

_PREDICATE_PATTERNS: Final[tuple[re.Pattern[str], ...]] = (
    re.compile(r"\b(?:is|are|was|were|does|do|did|has|have|had)\s+not\b"),
    re.compile(r"\bnot\s+(?:equal|greater|more|less|fewer|between|under|over|above|below)\b"),
    re.compile(r"\b(?:isn't|aren't|wasn't|weren't|doesn't|don't|didn't|hasn't|haven't|hadn't)\b"),
)

_SIMPLE_CUE = re.compile(
    r"\b(?:not|no|without|excluding|exclude|excluded|except|excepting|"
    r"neither|nor|never|none|nothing)\b|\bnon(?=[-\s])"
)


@dataclass(frozen=True)
class ComparisonPhrase:
    """A comparison idiom that must not be treated as a negation cue."""

    phrase: str
    operator: ComparisonOperator
    start: int
    end: int


@dataclass(frozen=True)
class NegationMarker:
    """One detected negation cue and the scope it appears to govern."""

    cue: str
    scope: NegationScope
    start: int
    end: int
    reason: str = ""


@dataclass(frozen=True)
class NegationAnalysis:
    """All negation and comparison evidence for one preprocessed query."""

    markers: tuple[NegationMarker, ...] = ()
    comparison_phrases: tuple[ComparisonPhrase, ...] = ()
    compound_negation: bool = False

    @property
    def has_negation(self) -> bool:
        return bool(self.markers)

    @property
    def operation_negated(self) -> bool:
        return any(marker.scope is NegationScope.OPERATION for marker in self.markers)

    def markers_for(self, scope: NegationScope) -> tuple[NegationMarker, ...]:
        return tuple(marker for marker in self.markers if marker.scope is scope)

    def covers(self, start: int, end: int) -> bool:
        """True when a negation marker overlaps ``[start, end)``."""

        return any(
            marker.start < end and start < marker.end for marker in self.markers
        )

    def comparison_for(self, start: int, end: int) -> ComparisonPhrase | None:
        for phrase in self.comparison_phrases:
            if phrase.start <= start and end <= phrase.end:
                return phrase
        return None


@dataclass(frozen=True)
class _Candidate:
    cue: str
    scope: NegationScope
    start: int
    end: int
    priority: int
    reason: str


def comparison_operator(text: str) -> ComparisonOperator | None:
    """Return the canonical operator for an exact comparison phrase."""

    folded = text.strip().casefold()
    for pattern, operator in COMPARISON_PHRASES:
        if re.fullmatch(pattern, folded):
            return operator
    return None


def _is_skippable_cue(text: str, start: int, end: int) -> bool:
    cue = text[start:end]
    after = text[end:]
    before = text[max(0, start - 14) : start]

    if cue == "not" and re.match(r"\s+only\b", after):
        return True
    if cue == "no":
        # "No. of items" and "no of items" are header text, not negation.
        if re.match(r"\.\s*(?:of\b|\d)", after):
            return True
        if re.match(r"\s+of\b", after):
            return True
    if cue == "non" and not re.match(r"[-\s]", after[:1]):
        return True
    if cue == "nor" and not re.search(r"\bneither\b", text[:end]):
        return True
    if cue == "no" and re.search(r"\b(?:have|has|had)\s*$", before):
        # "have no manager" is a missing-value predicate, still meaningful.
        return False
    return False


def _select_non_overlapping(
    candidates: list[_Candidate],
) -> tuple[_Candidate, ...]:
    selected: list[_Candidate] = []
    for candidate in sorted(
        candidates,
        key=lambda item: (item.priority, -(item.end - item.start), item.start),
    ):
        if any(
            candidate.start < kept.end and kept.start < candidate.end
            for kept in selected
        ):
            continue
        selected.append(candidate)
    return tuple(sorted(selected, key=lambda item: item.start))


def detect_negation(preprocessed: PreprocessedQuery) -> NegationAnalysis:
    """Detect negation cues and comparison idioms in one query."""

    text = preprocessed.normalized

    comparison_candidates: list[ComparisonPhrase] = []
    for pattern, operator in _COMPILED_COMPARISONS:
        for match in pattern.finditer(text):
            comparison_candidates.append(
                ComparisonPhrase(
                    phrase=match.group(0),
                    operator=operator,
                    start=match.start(),
                    end=match.end(),
                )
            )

    # Keep the longest comparison phrase at any overlapping position.
    comparison_candidates.sort(key=lambda item: (-(item.end - item.start), item.start))
    comparisons: list[ComparisonPhrase] = []
    for candidate in comparison_candidates:
        if any(
            candidate.start < kept.end and kept.start < candidate.end
            for kept in comparisons
        ):
            continue
        comparisons.append(candidate)
    comparisons.sort(key=lambda item: item.start)

    reserved = [(phrase.start, phrase.end) for phrase in comparisons]

    def overlaps_reserved(start: int, end: int) -> bool:
        return any(start < reserved_end and reserved_start < end for reserved_start, reserved_end in reserved)

    candidates: list[_Candidate] = []

    for pattern in _COMPOUND_PATTERNS:
        for match in pattern.finditer(text):
            if overlaps_reserved(match.start(), match.end()):
                continue
            if match.group(0).startswith("neither"):
                window = text[match.start() :]
                scope = (
                    NegationScope.PREDICATE
                    if re.search(
                        r"\b(?:is|are|was|were|>|<|=|greater|less|between|in)\b",
                        window,
                    )
                    else NegationScope.VALUE
                )
            else:
                scope = NegationScope.PREDICATE
            candidates.append(
                _Candidate(
                    cue=match.group(0),
                    scope=scope,
                    start=match.start(),
                    end=match.end(),
                    priority=0,
                    reason="negates the following filter expression",
                )
            )

    for pattern in _OPERATION_PATTERNS:
        for match in pattern.finditer(text):
            if overlaps_reserved(match.start(), match.end()):
                continue
            candidates.append(
                _Candidate(
                    cue=match.group(0),
                    scope=NegationScope.OPERATION,
                    start=match.start(),
                    end=match.end(),
                    priority=1,
                    reason="negates the requested operation",
                )
            )

    for pattern in _VALUE_PATTERNS:
        for match in pattern.finditer(text):
            if overlaps_reserved(match.start(), match.end()):
                continue
            candidates.append(
                _Candidate(
                    cue=match.group(0),
                    scope=NegationScope.VALUE,
                    start=match.start(),
                    end=match.end(),
                    priority=2,
                    reason="negates or excludes a value",
                )
            )

    for pattern in _PREDICATE_PATTERNS:
        for match in pattern.finditer(text):
            if overlaps_reserved(match.start(), match.end()):
                continue
            candidates.append(
                _Candidate(
                    cue=match.group(0),
                    scope=NegationScope.PREDICATE,
                    start=match.start(),
                    end=match.end(),
                    priority=3,
                    reason="negates a predicate or comparison",
                )
            )

    for match in _SIMPLE_CUE.finditer(text):
        if overlaps_reserved(match.start(), match.end()):
            continue
        if _is_skippable_cue(text, match.start(), match.end()):
            continue
        cue = match.group(0)
        if cue in {"without", "excluding", "except", "excepting", "neither", "nor", "non"}:
            scope = NegationScope.VALUE
            reason = "negates or excludes a value"
        elif cue == "not":
            after = text[match.end() : match.end() + 24]
            if re.match(
                r"\s+(?:in|one\s+of|any\s+of|between|greater|more|less|fewer|under|over|above|below|equal)\b",
                after,
            ):
                scope = NegationScope.PREDICATE
            else:
                scope = NegationScope.VALUE
            reason = "generic negation cue; scope resolved by context"
        elif cue == "never":
            scope = NegationScope.PREDICATE
            reason = "negates the following predicate or operation"
        else:
            scope = NegationScope.PREDICATE
            reason = "generic negation cue; scope resolved by context"
        candidates.append(
            _Candidate(
                cue=cue,
                scope=scope,
                start=match.start(),
                end=match.end(),
                priority=4,
                reason=reason,
            )
        )

    selected = _select_non_overlapping(candidates)
    markers = tuple(
        NegationMarker(
            cue=item.cue,
            scope=item.scope,
            start=item.start,
            end=item.end,
            reason=item.reason,
        )
        for item in selected
    )

    compound = any(
        item.priority == 0
        or (item.scope is NegationScope.PREDICATE and item.cue.startswith("neither"))
        for item in selected
    )

    return NegationAnalysis(
        markers=markers,
        comparison_phrases=tuple(comparisons),
        compound_negation=compound,
    )
