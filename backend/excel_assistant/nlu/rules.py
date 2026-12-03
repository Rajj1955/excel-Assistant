"""Rules-first intent classification and NLU orchestration.

The rule engine is the precision layer. It runs without spaCy, sentence
transformers or scikit-learn, so it is always available (degradation level L4).
Every rule is explicit and inspectable; a later semantic layer may only add
recall when the rules are not confident, never override high-confidence rules.

Intent dominance is deliberate rather than a raw maximum:

* an explicit formula-writing request beats the aggregate it mentions;
* a future-phase intent (lookup/chart/pivot) is recognised and tagged, so the
  planner can reject it with a structured error instead of silently
  substituting a Phase 1 operation;
* an aggregate, a row filter and a sort are composable in Phase 1, so their
  co-occurrence is not reported as intent ambiguity.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Final

from excel_assistant.config import AppConfig, ConfidenceConfig, load_config
from excel_assistant.errors import QueryTooComplexError
from excel_assistant.nlu.charts import parse_chart_evidence
from excel_assistant.nlu.conditions import ConditionParseResult, parse_conditions
from excel_assistant.nlu.entities import (
    EntityExtraction,
    extract_entities,
    extract_profile_evidence,
)
from excel_assistant.nlu.joins import parse_join_evidence
from excel_assistant.nlu.lookups import parse_lookup_evidence
from excel_assistant.nlu.negation import NegationAnalysis, detect_negation
from excel_assistant.nlu.pivots import has_pivot_cue, parse_pivot_evidence
from excel_assistant.nlu.preprocessing import PreprocessedQuery, preprocess_query
from excel_assistant.nlu.values import COUNT_TOKEN_SOURCE
from excel_assistant.schemas.nlu import (
    AggregateFunction,
    EntityKind,
    Intent,
    ModifierSpec,
    NLULayer,
    NLUResult,
    NegationScope,
    ProfileSpec,
)


@dataclass(frozen=True)
class IntentRule:
    """One inspectable pattern that votes for an intent."""

    rule_id: str
    intent: Intent
    pattern: re.Pattern[str]
    confidence: float
    aggregate_function: AggregateFunction | None = None
    reason: str = ""
    avoid: re.Pattern[str] | None = None


def _rule(
    rule_id: str,
    intent: Intent,
    pattern: str,
    confidence: float,
    *,
    aggregate_function: AggregateFunction | None = None,
    reason: str = "",
    avoid: str | None = None,
) -> IntentRule:
    return IntentRule(
        rule_id=rule_id,
        intent=intent,
        pattern=re.compile(pattern, re.IGNORECASE),
        confidence=confidence,
        aggregate_function=aggregate_function,
        reason=reason,
        avoid=re.compile(avoid, re.IGNORECASE) if avoid else None,
    )


INTENT_RULES: Final[tuple[IntentRule, ...]] = (
    # ---------------------------------------------------------------- schema
    _rule(
        "schema-columns",
        Intent.SCHEMA_QUERY,
        r"\b(?:what|which)\s+(?:columns?|fields?|headers?)\b",
        0.97,
        reason="asks which columns/fields exist",
    ),
    _rule(
        "schema-list",
        Intent.SCHEMA_QUERY,
        r"\b(?:list|show|display|tell\s+me|give\s+me)\s+(?:all\s+)?(?:the\s+)?"
        r"(?:columns?|fields?|headers?|sheets?|worksheets?|sheet\s+names?|"
        r"worksheet\s+names?)\b",
        0.96,
        reason="asks to list schema elements",
    ),
    _rule(
        "schema-structure",
        Intent.SCHEMA_QUERY,
        r"\b(?:schema|structure|layout)\b",
        0.9,
        reason="asks for workbook structure",
    ),
    _rule(
        "schema-count",
        Intent.SCHEMA_QUERY,
        r"\bhow\s+many\s+(?:rows?|columns?|sheets?|worksheets?)\b",
        0.96,
        reason="asks for a structural count",
    ),
    # ------------------------------------------------------------- aggregate
    _rule(
        "aggregate-sum",
        Intent.AGGREGATE,
        r"\b(?:sum|total|add\s+up|sum\s+up)\b",
        0.97,
        aggregate_function=AggregateFunction.SUM,
        reason="sum/total cue",
    ),
    _rule(
        "aggregate-average",
        Intent.AGGREGATE,
        r"\b(?:average|mean|avg)\b",
        0.97,
        aggregate_function=AggregateFunction.AVERAGE,
        reason="average/mean cue",
    ),
    _rule(
        "aggregate-count",
        Intent.AGGREGATE,
        r"\b(?:count|number\s+of|how\s+many)\b",
        0.94,
        aggregate_function=AggregateFunction.COUNT,
        reason="count cue",
    ),
    _rule(
        "aggregate-min",
        Intent.AGGREGATE,
        r"(?<!at\s)\b(?:minimum|min|lowest|smallest|least)\b",
        0.92,
        aggregate_function=AggregateFunction.MIN,
        reason="minimum cue",
    ),
    _rule(
        "aggregate-max",
        Intent.AGGREGATE,
        r"\b(?:maximum|max|highest|largest|greatest)\b",
        0.92,
        aggregate_function=AggregateFunction.MAX,
        reason="maximum cue",
    ),
    # ------------------------------------------------------------------ sort
    _rule(
        "sort-by",
        Intent.SORT_ROWS,
        r"\b(?:sort(?:ed)?|order(?:ed)?|arrange(?:d)?|rank(?:ed)?)\s+"
        r"(?:the\s+)?(?:rows?|records?|data|table|results?|employees?|items?|"
        r"customers?|products?)?\s*(?:by|on)\b",
        0.97,
        reason="explicit sort/order cue",
    ),
    _rule(
        "sort-limit",
        Intent.SORT_ROWS,
        rf"\b(?:top|bottom|first|last)\s+{COUNT_TOKEN_SOURCE}\b",
        0.94,
        reason="row limit cue",
    ),
    _rule(
        "sort-superlative-row",
        Intent.SORT_ROWS,
        r"\b(?:employees?|rows?|records?|customers?|products?|items?|people|"
        r"persons?|entries?)\b.*?\b(?:with|having|by)\b.*?"
        r"\b(?:highest|lowest|largest|smallest|greatest|maximum|minimum)\b",
        0.95,
        reason="selects a row by a superlative",
    ),
    _rule(
        "sort-direction",
        Intent.SORT_ROWS,
        r"\b(?:ascending|descending|asc|desc)\b",
        0.85,
        reason="direction cue",
    ),
    # --------------------------------------------------------------- profile
    _rule(
        "profile-cue",
        Intent.PROFILE,
        r"\b(?:tell\s+me\s+(?:about|of)"
        r"|(?:show|give)\s+(?:me\s+)?(?:the\s+)?"
        r"(?:info|information|details?|profile|record|data)\s+"
        r"(?:for|on|about|of)"
        r"|(?:profile|details?|info|information)\s+(?:for|on|about|of))\b",
        0.94,
        reason="person/entity profile cue",
    ),
    # ---------------------------------------------------------------- filter
    _rule(
        "filter-where",
        Intent.FILTER_ROWS,
        r"\b(?:where|having|whose)\b",
        0.9,
        reason="explicit filter clause",
    ),
    _rule(
        "filter-verb",
        Intent.FILTER_ROWS,
        r"\b(?:filter|show|list|display|find|get|select|return|give\s+me|fetch)\b",
        0.8,
        reason="row-listing verb",
    ),
    _rule(
        "filter-exclusion",
        Intent.FILTER_ROWS,
        r"\b(?:excluding|except(?:\s+for)?|without|other\s+than|apart\s+from|"
        r"aside\s+from|neither)\b",
        0.88,
        reason="exclusion cue",
    ),
    _rule(
        "filter-comparison",
        Intent.FILTER_ROWS,
        r"\b(?:greater\s+than|less\s+than|more\s+than|fewer\s+than|"
        r"over|under|above|below|between|not\s+in|excluding)\b",
        0.84,
        reason="comparison cue",
    ),
    _rule(
        "filter-aggregate-comparison",
        Intent.FILTER_ROWS,
        r"\b(?:more|greater|higher|less|fewer|lower)\s+than\s+(?:the\s+)?"
        r"(?:average|mean|total|sum|minimum|min|maximum|max)\b"
        r"|\b(?:above|below|over|under)\s+(?:the\s+)?"
        r"(?:average|mean|total)\b",
        0.98,
        reason="compares rows against an aggregate value",
    ),
    _rule(
        "filter-threshold",
        Intent.FILTER_ROWS,
        r"\b\d+(?:\.\d+)?\s*(?:k|m|b|thousand|million|billion)?\s+"
        r"(?:or|and)\s+(?:more|less|greater|fewer)\b",
        0.82,
        reason="threshold comparison",
    ),
    _rule(
        "filter-missing-value",
        Intent.FILTER_ROWS,
        r"\b(?:with|having|have|has|had)\s+no\s+[a-z]"
        r"|\b(?:employees?|rows?|records?|customers?|products?|items?|people|"
        r"staff|entries?)\s+without\s+(?:a\s+|an\s+)?[a-z]",
        0.86,
        reason="missing-value predicate",
    ),
    _rule(
        "filter-restrictive",
        Intent.FILTER_ROWS,
        r"\b(?:who|that|which)\s+(?:is|are|was|were)\s+"
        r"(?:not\s+)?(?:in|one\s+of)\b",
        0.86,
        reason="restrictive membership clause",
    ),
    # --------------------------------------------------------------- formula
    _rule(
        "formula-write",
        Intent.FORMULA_WRITE,
        r"\b(?:write|add|insert|create|put|place|enter|generate)\b.*?\bformula\b",
        0.98,
        reason="explicit formula-writing request",
    ),
    _rule(
        "formula-mention",
        Intent.FORMULA_WRITE,
        r"\bformula\b.*?\b(?:in|into|for|on)\b",
        0.93,
        reason="formula placement cue",
    ),
    _rule(
        "formula-function",
        Intent.FORMULA_WRITE,
        r"\b(?:sumifs?|countifs?|averageifs?|maxifs?|minifs?)\b",
        0.95,
        reason="named Excel aggregate function",
    ),
    # ------------------------------------------------------------------ join
    _rule(
        "join-inner",
        Intent.JOIN,
        r"\binner\s+join\b",
        0.99,
        reason="explicit inner join",
    ),
    _rule(
        "join-left",
        Intent.JOIN,
        r"\bleft(?:\s+outer)?\s+join\b",
        0.99,
        reason="explicit left join",
    ),
    _rule(
        "join-unsupported-type",
        Intent.JOIN,
        r"\b(?:right(?:\s+outer)?|full(?:\s+outer)?|cross|outer)\s+join\b",
        0.99,
        avoid=r"\b(?:left|right|full)\s+outer\s+join\b",
        reason="unsupported join type is recognised and rejected",
    ),
    _rule(
        "join-verb",
        Intent.JOIN,
        r"\bjoin\b",
        0.95,
        reason="join cue",
    ),
    # ---------------------------------------------------------------- lookup
    _rule(
        "lookup-function",
        Intent.LOOKUP,
        r"\b(?:vlookup|xlookup|index\s*[- ]?match)\b",
        0.99,
        reason="explicit lookup function",
    ),
    _rule(
        "lookup-verb",
        Intent.LOOKUP,
        r"\b(?:look\s*up|lookup|match)\b.*?\b(?:in|from|against|another)\b"
        r".*?\b(?:sheet|worksheet|table|column)\b",
        0.9,
        reason="cross-table lookup cue",
    ),
    # ----------------------------------------------------------------- chart
    _rule(
        "chart",
        Intent.CREATE_CHART,
        r"\b(?:chart|graph|plot|visuali[sz]e|visuali[sz]ation)\b",
        0.97,
        reason="chart/graph cue",
    ),
    # ----------------------------------------------------------------- pivot
    _rule(
        "pivot",
        Intent.PIVOT_SUMMARY,
        r"\bpivot(?:\s+table)?\b",
        0.99,
        reason="explicit pivot cue",
    ),
    _rule(
        "summary-table",
        Intent.PIVOT_SUMMARY,
        r"\bsummary\s+table\b",
        0.97,
        reason="summary-table cue",
    ),
    _rule(
        "group-by",
        Intent.PIVOT_SUMMARY,
        r"\bgroup\s+by\b",
        0.97,
        reason="group-by cue",
    ),
    _rule(
        "aggregate-by",
        Intent.PIVOT_SUMMARY,
        r"\b(?:sum|total|average|mean|count|number\s+of|minimum|maximum|min|max)"
        r"\b.*?\b(?:by|per)\b",
        0.93,
        reason="aggregate grouped by a field",
        avoid=r"\b(?:sort(?:ed)?|order(?:ed)?|rank(?:ed)?)\b",
    ),
    _rule(
        "aggregate-each",
        Intent.PIVOT_SUMMARY,
        r"\b(?:sum|total|average|mean|count|minimum|maximum)\b.*?\bfor\s+each\b",
        0.93,
        reason="aggregate for each field",
    ),
)

_UNSUPPORTED_AGGREGATE: Final[re.Pattern[str]] = re.compile(
    r"\b(?:median|mode|standard\s+deviation|std\s*dev|variance|percentile|"
    r"quartile|geometric\s+mean)\b",
    re.IGNORECASE,
)

_FUTURE_INTENTS: Final[frozenset[Intent]] = frozenset(
    {Intent.LOOKUP, Intent.JOIN, Intent.CREATE_CHART, Intent.PIVOT_SUMMARY}
)


@dataclass(frozen=True)
class IntentCandidate:
    """The best evidence for one intent."""

    intent: Intent
    confidence: float
    rule_ids: tuple[str, ...] = ()
    aggregate_function: AggregateFunction | None = None
    reasons: tuple[str, ...] = ()


@dataclass(frozen=True)
class IntentDecision:
    """Intent, candidates and ambiguity evidence before confidence gating."""

    intent: Intent
    aggregate_function: AggregateFunction | None
    candidates: tuple[IntentCandidate, ...]
    matched_rule_ids: tuple[str, ...]
    ambiguities: tuple[str, ...] = ()
    warnings: tuple[str, ...] = ()

    @property
    def confidence(self) -> float:
        for candidate in self.candidates:
            if candidate.intent is self.intent:
                return candidate.confidence
        return 0.0

    @property
    def intent_top_two_gap(self) -> float | None:
        if len(self.candidates) < 2:
            return None
        return abs(self.candidates[0].confidence - self.candidates[1].confidence)


@dataclass(frozen=True)
class RuleInterpretation:
    """Complete rules-layer interpretation of one query."""

    result: NLUResult
    candidates: tuple[IntentCandidate, ...]
    matched_rule_ids: tuple[str, ...]
    ambiguities: tuple[str, ...] = ()
    warnings: tuple[str, ...] = ()

    @property
    def intent_confidence(self) -> float:
        for candidate in self.candidates:
            if candidate.intent is self.result.intent:
                return candidate.confidence
        return 0.0

    @property
    def intent_top_two_gap(self) -> float | None:
        if len(self.candidates) < 2:
            return None
        return abs(self.candidates[0].confidence - self.candidates[1].confidence)


def _dedupe(values: list[str]) -> tuple[str, ...]:
    seen: set[str] = set()
    output: list[str] = []
    for value in values:
        if value in seen:
            continue
        seen.add(value)
        output.append(value)
    return tuple(output)


def _collect_candidates(
    preprocessed: PreprocessedQuery,
) -> tuple[IntentCandidate, ...]:
    by_intent: dict[Intent, list[IntentRule]] = {}
    for rule in INTENT_RULES:
        if rule.pattern.search(preprocessed.normalized) is None:
            continue
        if rule.avoid is not None and rule.avoid.search(preprocessed.normalized):
            continue
        by_intent.setdefault(rule.intent, []).append(rule)

    candidates: list[IntentCandidate] = []
    for intent, rules in by_intent.items():
        ordered = sorted(rules, key=lambda item: item.confidence, reverse=True)
        best = ordered[0]
        candidates.append(
            IntentCandidate(
                intent=intent,
                confidence=best.confidence,
                rule_ids=tuple(rule.rule_id for rule in ordered),
                aggregate_function=best.aggregate_function,
                reasons=tuple(rule.reason for rule in ordered if rule.reason),
            )
        )
    return tuple(sorted(candidates, key=lambda item: (-item.confidence, item.intent.value)))


def _best_aggregate(
    candidates: tuple[IntentCandidate, ...],
) -> tuple[AggregateFunction | None, tuple[str, ...]]:
    aggregate_candidates = [
        candidate
        for candidate in candidates
        if candidate.aggregate_function is not None
        and candidate.intent is Intent.AGGREGATE
    ]
    if not aggregate_candidates:
        return None, ()
    functions = {candidate.aggregate_function for candidate in aggregate_candidates}
    warnings: list[str] = []
    if len(functions) > 1:
        warnings.append(
            "multiple-aggregate-functions: more than one aggregate was "
            "requested; the highest-confidence function was selected and "
            "clarification may be required."
        )
    return aggregate_candidates[0].aggregate_function, tuple(warnings)


def _incompatible(
    winner: Intent,
    other: Intent,
) -> bool:
    if winner is other:
        return False
    if winner is Intent.UNKNOWN or other is Intent.UNKNOWN:
        return False
    future = (Intent.LOOKUP, Intent.JOIN, Intent.CREATE_CHART, Intent.PIVOT_SUMMARY)
    if winner in future and other in future:
        return True
    if winner is Intent.SCHEMA_QUERY and other in {
        Intent.AGGREGATE,
        Intent.FILTER_ROWS,
        Intent.SORT_ROWS,
    }:
        return True
    if other is Intent.SCHEMA_QUERY and winner in {
        Intent.AGGREGATE,
        Intent.FILTER_ROWS,
        Intent.SORT_ROWS,
    }:
        return True
    # Aggregate, filter and sort are composable in Phase 1.
    return False


def classify_intent(
    preprocessed: PreprocessedQuery,
    *,
    conditions: ConditionParseResult,
    negation: NegationAnalysis,
    config: ConfidenceConfig | None = None,
    profile: ProfileSpec | None = None,
) -> IntentDecision:
    """Choose the winning intent and preserve the alternatives."""

    confidence_config = config or ConfidenceConfig()
    unsupported = _UNSUPPORTED_AGGREGATE.search(preprocessed.normalized)
    candidates = _collect_candidates(preprocessed)
    if profile is None:
        # A profile cue without a usable target name is not profile evidence;
        # keep the generic row-listing fallback instead of guessing a person.
        candidates = tuple(
            candidate
            for candidate in candidates
            if candidate.intent is not Intent.PROFILE
        )

    if unsupported is not None:
        function = unsupported.group(0)
        warning = (
            f"unsupported-aggregate: '{function}' is not an approved Phase 1 "
            "aggregate and will not be mapped to another function."
        )
        unknown = IntentCandidate(
            intent=Intent.UNKNOWN,
            confidence=0.95,
            rule_ids=("unsupported-aggregate",),
            reasons=(warning,),
        )
        return IntentDecision(
            intent=Intent.UNKNOWN,
            aggregate_function=None,
            candidates=(unknown,),
            matched_rule_ids=("unsupported-aggregate",),
            warnings=(warning,),
        )

    candidate_by_intent = {candidate.intent: candidate for candidate in candidates}

    winner: Intent = Intent.UNKNOWN
    warnings: list[str] = []

    formula = candidate_by_intent.get(Intent.FORMULA_WRITE)
    future_candidates = [
        candidate
        for candidate in candidates
        if candidate.intent in _FUTURE_INTENTS
    ]
    schema = candidate_by_intent.get(Intent.SCHEMA_QUERY)
    profile_candidate = candidate_by_intent.get(Intent.PROFILE)

    if formula is not None and formula.confidence >= 0.95:
        winner = Intent.FORMULA_WRITE
    elif future_candidates:
        winner = future_candidates[0].intent
    elif formula is not None:
        winner = Intent.FORMULA_WRITE
    elif profile_candidate is not None:
        winner = Intent.PROFILE
    elif schema is not None:
        winner = Intent.SCHEMA_QUERY
    else:
        phase_one = [
            candidate
            for candidate in candidates
            if candidate.intent in (Intent.AGGREGATE, Intent.SORT_ROWS, Intent.FILTER_ROWS)
        ]
        if phase_one:
            priority = {
                Intent.AGGREGATE: 2,
                Intent.SORT_ROWS: 1,
                Intent.FILTER_ROWS: 0,
            }
            phase_one.sort(
                key=lambda item: (-item.confidence, -priority[item.intent])
            )
            winner = phase_one[0].intent

    if winner is Intent.UNKNOWN:
        if conditions.has_conditions or conditions.value_entities:
            winner = Intent.FILTER_ROWS
            candidates = tuple(
                sorted(
                    candidates
                    + (
                        IntentCandidate(
                            intent=Intent.FILTER_ROWS,
                            confidence=0.9,
                            rule_ids=("condition-evidence",),
                            reasons=("filter conditions were detected",),
                        ),
                    ),
                    key=lambda item: (-item.confidence, item.intent.value),
                )
            )
        else:
            warning = "intent-not-recognized: no supported intent rule matched."
            warnings.append(warning)
            candidates = (
                IntentCandidate(
                    intent=Intent.UNKNOWN,
                    confidence=0.3,
                    rule_ids=("no-match",),
                    reasons=(warning,),
                ),
            )

    aggregate_function: AggregateFunction | None = None
    aggregate_warnings: tuple[str, ...] = ()
    if winner in (Intent.AGGREGATE, Intent.PIVOT_SUMMARY, Intent.FORMULA_WRITE):
        aggregate_function, aggregate_warnings = _best_aggregate(candidates)
        warnings.extend(aggregate_warnings)

    ambiguities: list[str] = []
    for candidate in candidates:
        if candidate.intent is winner:
            continue
        if _incompatible(winner, candidate.intent):
            gap = abs(
                candidate_by_intent.get(winner, IntentCandidate(winner, 0.0)).confidence
                - candidate.confidence
            )
            if gap < confidence_config.ambiguity_gap:
                ambiguities.append(
                    "intent-ambiguity: "
                    f"'{winner.value}' and '{candidate.intent.value}' are both "
                    f"plausible (gap {gap:.2f})."
                )
                break

    if negation.operation_negated:
        warnings.append(
            "operation-negated: the user negated the requested operation; it "
            "must not be executed without explicit confirmation."
        )

    return IntentDecision(
        intent=winner,
        aggregate_function=aggregate_function,
        candidates=candidates,
        matched_rule_ids=tuple(
            rule_id for candidate in candidates for rule_id in candidate.rule_ids
        ),
        ambiguities=_dedupe(ambiguities),
        warnings=_dedupe(warnings),
    )


_VALUE_BINDING_WARNING: Final[str] = (
    "value-filter-evidence: value evidence requires workbook-aware binding "
    "to an anchored column."
)


def _anchored_value_warnings(
    warnings: tuple[str, ...],
    entities: tuple[object, ...],
    *,
    aggregate_function: AggregateFunction | None,
    sorts: tuple[object, ...],
    conditions: ConditionParseResult,
) -> tuple[str, ...]:
    """Reclassify value-only evidence when an explicit field anchors it.

    A row noun plus a preposition still does not name a filter column. When the
    same query names an aggregate or sort column, however, that column fixes
    the worksheet and the workbook-aware planner can bind the surviving value
    evidence deterministically. This is distinct from a genuinely unresolved
    filter with no anchor, which keeps its absolute clarification gate.
    """

    has_value = any(
        getattr(entity, "kind", None) is EntityKind.VALUE for entity in entities
    )
    has_anchor = (
        aggregate_function is not None
        or any(getattr(sort, "field", None) is not None for sort in sorts)
    )
    if not has_value or not has_anchor:
        return warnings
    if conditions.conditions or conditions.condition_group is not None:
        # Explicit predicates are already workbook-bound; do not reinterpret
        # their literals as additional filters.
        return warnings
    return tuple(
        _VALUE_BINDING_WARNING
        if warning.startswith("unresolved-filter-field:")
        else warning
        for warning in warnings
    )


_OPERATION_NEGATED_WARNING: Final[str] = (
    "operation-negated: the user negated the requested operation; it "
    "must not be executed without explicit confirmation."
)

_LOOKUP_ACTION_PATTERN: Final[re.Pattern[str]] = re.compile(
    r"^(?:vlookup|xlookup|index\s*[- ]?match|look\s+up|lookup|match)\b",
    re.IGNORECASE,
)

_JOIN_ACTION_PATTERN: Final[re.Pattern[str]] = re.compile(
    r"^(?:(?:inner|left(?:\s+outer)?|right(?:\s+outer)?|full(?:\s+outer)?|cross|outer)\s+)?join\b",
    re.IGNORECASE,
)


def _lookup_negation_modifier(
    preprocessed: PreprocessedQuery,
    negation: NegationAnalysis,
    decision: IntentDecision,
    modifiers: ModifierSpec,
) -> ModifierSpec:
    """Treat a negation cue directly before a lookup action as operation scope.

    The general negation classifier only knows Phase 1 action verbs. Lookup
    verbs are recognised here without changing that shared classifier, so a
    negated lookup is still blocked and is never silently executed.
    """

    if decision.intent is not Intent.LOOKUP or modifiers.negated:
        return modifiers
    for marker in negation.markers:
        remainder = preprocessed.normalized[marker.end :].lstrip()
        if _LOOKUP_ACTION_PATTERN.match(remainder) is not None:
            return ModifierSpec(
                negated=True,
                negation_scope=NegationScope.OPERATION,
                superlative=modifiers.superlative,
                comparison=modifiers.comparison,
            )
    return modifiers


def _join_negation_modifier(
    preprocessed: PreprocessedQuery,
    negation: NegationAnalysis,
    decision: IntentDecision,
    modifiers: ModifierSpec,
) -> ModifierSpec:
    """Treat a negation cue directly before a join action as operation scope."""

    if decision.intent is not Intent.JOIN or modifiers.negated:
        return modifiers
    for marker in negation.markers:
        remainder = preprocessed.normalized[marker.end :].lstrip()
        if _JOIN_ACTION_PATTERN.match(remainder) is not None:
            return ModifierSpec(
                negated=True,
                negation_scope=NegationScope.OPERATION,
                superlative=modifiers.superlative,
                comparison=modifiers.comparison,
            )
    return modifiers


class RuleEngine:
    """Rules-only NLU front end."""

    def __init__(self, config: AppConfig | None = None) -> None:
        self._config = config or load_config()

    @property
    def config(self) -> AppConfig:
        return self._config

    def interpret(self, query: str) -> RuleInterpretation:
        limit = self._config.query.max_chars
        if len(query) > limit:
            raise QueryTooComplexError(
                "query exceeds the safe input length",
                details={
                    "kind": "length",
                    "limit": limit,
                    "length": len(query),
                },
            )

        preprocessed = preprocess_query(query)
        negation = detect_negation(preprocessed)
        conditions = parse_conditions(
            preprocessed,
            negation=negation,
            max_depth=self._config.query.max_parse_depth,
        )
        profile = extract_profile_evidence(preprocessed)
        decision = classify_intent(
            preprocessed,
            conditions=conditions,
            negation=negation,
            config=self._config.confidence,
            profile=profile,
        )
        entity_extraction = extract_entities(
            preprocessed,
            intent=decision.intent,
            aggregate_function=decision.aggregate_function,
            negation=negation,
            conditions=conditions,
        )
        lookup = (
            parse_lookup_evidence(preprocessed)
            if decision.intent is Intent.LOOKUP
            else None
        )
        join = (
            parse_join_evidence(preprocessed)
            if decision.intent is Intent.JOIN
            else None
        )
        chart = (
            parse_chart_evidence(preprocessed)
            if decision.intent is Intent.CREATE_CHART
            else None
        )
        pivot = (
            parse_pivot_evidence(
                preprocessed,
                conditions=conditions.conditions,
                condition_group=conditions.condition_group,
            )
            if decision.intent is Intent.PIVOT_SUMMARY
            or has_pivot_cue(preprocessed)
            else None
        )
        modifiers = _lookup_negation_modifier(
            preprocessed,
            negation,
            decision,
            entity_extraction.modifiers,
        )
        modifiers = _join_negation_modifier(
            preprocessed,
            negation,
            decision,
            modifiers,
        )

        warnings: list[str] = []
        warnings.extend(conditions.warnings)
        warnings.extend(decision.warnings)
        warnings.extend(decision.ambiguities)
        warnings.extend(entity_extraction.warnings)
        if lookup is not None:
            warnings.extend(lookup.warnings)
        if join is not None:
            warnings.extend(join.warnings)
        if chart is not None:
            warnings.extend(chart.warnings)
        if pivot is not None:
            warnings.extend(pivot.warnings)
        if modifiers.negated and not any(
            warning.startswith("operation-negated:") for warning in warnings
        ):
            warnings.append(_OPERATION_NEGATED_WARNING)
        warnings = list(
            _anchored_value_warnings(
                tuple(warnings),
                entity_extraction.entities,
                aggregate_function=decision.aggregate_function,
                sorts=entity_extraction.sorts,
                conditions=conditions,
            )
        )

        # A schema question describes the workbook; it does not filter rows.
        # Suppress condition evidence that the generic clause parser may have
        # found in phrases such as "which columns are in the sheet". A profile
        # request is likewise resolved by the evaluator's all-sheet name search,
        # so a spurious clause found inside "tell me about <name> in <place>"
        # must not become an unresolved predicate.
        is_schema = decision.intent is Intent.SCHEMA_QUERY
        suppress_conditions = is_schema or decision.intent is Intent.PROFILE
        result = NLUResult(
            raw_query=preprocessed.raw,
            preprocessed_query=preprocessed.normalized,
            intent=decision.intent,
            aggregate_function=decision.aggregate_function,
            entities=entity_extraction.entities,
            conditions=() if suppress_conditions else conditions.conditions,
            condition_group=None if suppress_conditions else conditions.condition_group,
            sorts=() if is_schema else entity_extraction.sorts,
            modifiers=modifiers,
            profile=profile if decision.intent is Intent.PROFILE else None,
            lookup=lookup.spec if lookup is not None else None,
            join=join.spec if join is not None else None,
            chart=chart.spec if chart is not None else None,
            pivot=pivot.spec if pivot is not None else None,
            layer=NLULayer.RULES,
            warnings=_dedupe(warnings),
        )
        return RuleInterpretation(
            result=result,
            candidates=decision.candidates,
            matched_rule_ids=decision.matched_rule_ids,
            ambiguities=decision.ambiguities,
            warnings=_dedupe(warnings),
        )


def interpret_query(
    query: str,
    *,
    config: AppConfig | None = None,
) -> RuleInterpretation:
    """Convenience wrapper around :class:`RuleEngine`."""

    return RuleEngine(config=config).interpret(query)
