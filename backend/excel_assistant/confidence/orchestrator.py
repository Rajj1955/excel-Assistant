"""Deterministic, rules-first confidence orchestration (Step 5).

Decision order is fixed:

1. phase gating and Step 3 safety warnings (absolute vetoes);
2. rules resolution — a resolved rule result short-circuits and the semantic
   model is never called;
3. advisory semantic fallback — only when rules did not resolve the query;
4. calibrated banding, conflict detection and clarification.

Every outcome carries the original Step 3 ``NLUResult`` unchanged, so
negation, ambiguity and unresolved-filter evidence cannot be lost.
"""

from __future__ import annotations

from typing import Any, Protocol

from excel_assistant.config import AppConfig, load_config
from excel_assistant.enums import Decision, OutputMode
from excel_assistant.errors import ModelArtifactError, ModelUnavailableError
from excel_assistant.nlu import interpret_query
from excel_assistant.schemas.confidence import (
    ConfidenceBand,
    ConfidenceDecision,
    ConfidenceSource,
    ModelPrediction,
)
from excel_assistant.schemas.dialogue import ClarificationKind, QuickReply
from excel_assistant.schemas.nlu import (
    ConfidenceReport,
    Intent,
    NLULayer,
    NLUResult,
    intent_phase,
)

_BLOCKING_WARNING_PREFIXES: tuple[str, ...] = (
    "unresolved-filter-field:",
    "missing-value-filter:",
    "intent-not-recognized:",
    "unsupported-aggregate:",
    "multiple-aggregate-functions:",
    "unsupported-pivot-output-mode:",
    "unsupported-pivot-aggregate:",
    "ambiguous-pivot-evidence:",
    "missing-pivot-row:",
    "missing-pivot-value:",
)

# Step 3 evidence that must survive semantic fallback. These are narrower than
# ``_BLOCKING_WARNING_PREFIXES``: ``intent-not-recognized`` is what the fallback
# exists to recover from, whereas these warnings describe an actual unresolved
# column, value or operator that a calibrated score cannot repair.
_EXECUTION_BLOCKER_PREFIXES: tuple[str, ...] = (
    "unresolved-filter-field:",
    "missing-value-filter:",
    "multiple-aggregate-functions:",
    "unsupported-pivot-output-mode:",
    "unsupported-pivot-aggregate:",
    "ambiguous-pivot-evidence:",
    "missing-pivot-row:",
    "missing-pivot-value:",
)

# Checkpoint 1 lookup evidence is unresolved until every executable parameter is
# present. A semantic prediction supplies intent only; it can never manufacture
# a lookup spec, so it cannot satisfy this branch on its own.
_LOOKUP_PARAMETER_WARNING_PREFIXES: tuple[str, ...] = (
    "ambiguous-lookup-evidence:",
    "missing-lookup-method:",
    "missing-lookup-value:",
    "missing-lookup-key:",
    "missing-lookup-return-field:",
    "unsupported-lookup-value:",
    "unsupported-lookup-approximate:",
)

# Join evidence is unresolved until both sheets, both keys, an approved join
# type and at least one explicit projection are present. Semantic predictions
# supply intent only; they can never author a join spec.
_JOIN_PARAMETER_WARNING_PREFIXES: tuple[str, ...] = (
    "ambiguous-join-evidence:",
    "missing-join-type:",
    "missing-join-left-sheet:",
    "missing-join-right-sheet:",
    "missing-join-left-key:",
    "missing-join-right-key:",
    "missing-join-projection:",
    "unsupported-join-evidence:",
)

# Chart evidence is unresolved until a supported type, exactly one category
# and at least one value field are present. A semantic prediction
# supplies intent only; it can never author a chart spec.
_CHART_PARAMETER_WARNING_PREFIXES: tuple[str, ...] = (
    "ambiguous-chart-evidence:",
    "missing-chart-type:",
    "unsupported-chart-type:",
    "missing-chart-category:",
    "missing-chart-value:",
)

# Static pivot evidence is executable only when rows, values and an explicit
# aggregate for every value are present. Semantic intent alone cannot author a
# pivot specification.
_PIVOT_PARAMETER_WARNING_PREFIXES: tuple[str, ...] = (
    "unsupported-pivot-output-mode:",
    "unsupported-pivot-aggregate:",
    "ambiguous-pivot-evidence:",
    "missing-pivot-row:",
    "missing-pivot-value:",
)


class SemanticPredictor(Protocol):
    """Minimal interface the orchestrator needs from a semantic fallback."""

    def predict(self, query: str) -> ModelPrediction | None: ...


def _rule_confidence(interpretation: Any) -> float:
    for candidate in interpretation.candidates:
        if candidate.intent is interpretation.result.intent:
            return float(candidate.confidence)
    return 0.0


def _rule_gap(interpretation: Any) -> float | None:
    candidates = interpretation.candidates
    if len(candidates) < 2:
        return None
    return abs(float(candidates[0].confidence) - float(candidates[1].confidence))


def _has_warning(result: NLUResult, prefix: str) -> bool:
    return any(warning.startswith(prefix) for warning in result.warnings)


def _has_execution_blocker(
    result: NLUResult, ambiguities: tuple[str, ...]
) -> bool:
    """Whether Step 3 evidence forbids automatic execution of a proposal."""

    return bool(ambiguities) or any(
        warning.startswith(_EXECUTION_BLOCKER_PREFIXES)
        for warning in result.warnings
    )


def _params_sufficient(result: NLUResult, intent: Intent | None = None) -> bool:
    """Whether the result already carries the parameters an intent needs.

    The orchestrator never fills a missing parameter: insufficiency becomes a
    clarification, never a guessed column, value, operator or aggregate.
    """

    target = intent if intent is not None else result.intent
    if target is Intent.SCHEMA_QUERY:
        return True
    if target is Intent.PROFILE:
        profile = result.profile
        return profile is not None and bool(profile.target.strip())
    if target is Intent.UNKNOWN:
        return False
    if target is Intent.AGGREGATE:
        return result.aggregate_function is not None
    if target is Intent.FILTER_ROWS:
        return bool(result.conditions or result.condition_group)
    if target is Intent.SORT_ROWS:
        return bool(result.sorts)
    if target is Intent.FORMULA_WRITE:
        return bool(result.entities)
    if target is Intent.LOOKUP:
        # A proposed semantic lookup still has no rules-authored spec, so it
        # remains insufficient. The planner independently rejects decisions
        # whose source is semantic; this gate keeps the orchestrator consistent.
        lookup = result.lookup
        if lookup is None:
            return False
        if lookup.mode is None or lookup.approximate:
            return False
        if (
            lookup.lookup_value is None
            or lookup.lookup_field is None
            or lookup.return_field is None
        ):
            return False
        warnings = result.warnings + lookup.warnings
        return not any(
            warning.startswith(_LOOKUP_PARAMETER_WARNING_PREFIXES)
            for warning in warnings
        )
    if target is Intent.JOIN:
        join = result.join
        if join is None:
            return False
        if (
            join.how is None
            or join.left_sheet is None
            or join.right_sheet is None
            or join.left_key is None
            or join.right_key is None
            or not join.projections
        ):
            return False
        warnings = result.warnings + join.warnings
        return not any(
            warning.startswith(_JOIN_PARAMETER_WARNING_PREFIXES)
            for warning in warnings
        )
    if target is Intent.CREATE_CHART:
        chart = result.chart
        if chart is None:
            return False
        if (
            chart.chart_type is None
            or chart.category_field is None
            or not chart.value_fields
        ):
            return False
        warnings = result.warnings + chart.warnings
        return not any(
            warning.startswith(_CHART_PARAMETER_WARNING_PREFIXES)
            for warning in warnings
        )
    if target is Intent.PIVOT_SUMMARY:
        pivot = result.pivot
        if pivot is None:
            return False
        # Unstated output mode is intentionally defaulted to summary_table by
        # the planner; only an explicitly unsupported mode blocks execution.
        if pivot.output_mode is not None and pivot.output_mode is not OutputMode.SUMMARY_TABLE:
            return False
        if not pivot.rows or not pivot.values:
            return False
        if any(item.function is None for item in pivot.values):
            return False
        warnings = result.warnings + pivot.warnings
        return not any(
            warning.startswith(_PIVOT_PARAMETER_WARNING_PREFIXES)
            for warning in warnings
        )
    return False


def _rules_unresolved(result: NLUResult, interpretation: Any) -> bool:
    if result.intent is Intent.UNKNOWN:
        return True
    if interpretation.ambiguities:
        return True
    if any(
        warning.startswith(_BLOCKING_WARNING_PREFIXES)
        for warning in result.warnings
    ):
        return True
    return not _params_sufficient(result)


def _band(prediction: ModelPrediction, config: AppConfig) -> ConfidenceBand:
    policy = config.orchestration
    if (
        prediction.calibrated_confidence >= policy.high_threshold
        and prediction.top_two_gap >= policy.min_top_two_gap
    ):
        return ConfidenceBand.HIGH
    if prediction.calibrated_confidence >= policy.medium_threshold:
        return ConfidenceBand.MEDIUM
    return ConfidenceBand.LOW


def _confidence_report(
    *,
    intent_score: float,
    gap: float | None,
    unresolved: bool,
    ambiguities: tuple[str, ...],
    parameters_sufficient: bool,
    notes: tuple[str, ...],
) -> ConfidenceReport:
    return ConfidenceReport(
        intent=max(0.0, min(1.0, intent_score)),
        entity_resolution=0.0 if unresolved else 1.0,
        schema_validity=1.0,
        required_parameters=1.0 if parameters_sufficient else 0.0,
        ambiguity=1.0 if ambiguities else 0.0,
        intent_top_two_gap=(
            None if gap is None else max(0.0, min(1.0, float(gap)))
        ),
        notes=notes,
    )


def _options(intent: Intent | None, *, include_rephrase: bool = True) -> tuple[QuickReply, ...]:
    options: list[QuickReply] = []
    if intent is not None and intent is not Intent.UNKNOWN:
        options.append(
            QuickReply(label=f"Use '{intent.value}'", value=intent.value)
        )
    if include_rephrase:
        options.append(QuickReply(label="Rephrase the request", value="rephrase"))
    return tuple(options)


class ConfidenceOrchestrator:
    """Turn a rules interpretation plus optional semantic advice into a decision."""

    def __init__(
        self,
        config: AppConfig | None = None,
        *,
        predictor: SemanticPredictor | None = None,
        interpret: Any | None = None,
    ) -> None:
        self.config = config or load_config()
        self.predictor = predictor
        self._interpret = interpret or interpret_query

    def orchestrate(self, query: str) -> ConfidenceDecision:
        interpretation = self._interpret(query, config=self.config)
        result = interpretation.result
        rule_confidence = _rule_confidence(interpretation)
        rule_gap = _rule_gap(interpretation)
        ambiguities = tuple(interpretation.ambiguities)
        unresolved = _rules_unresolved(result, interpretation)
        sufficient = _params_sufficient(result)

        # 1. Absolute vetoes: phase gating and unsupported aggregates.
        if intent_phase(result.intent) > self.config.phase.current_phase:
            return self._build(
                result=result,
                decision=Decision.REJECT,
                band=ConfidenceBand.UNSUPPORTED,
                source=ConfidenceSource.RULES,
                reasons=(
                    f"phase-gated: '{result.intent.value}' requires phase "
                    f"{intent_phase(result.intent)}; current phase is "
                    f"{self.config.phase.current_phase}",
                ),
                intent_score=rule_confidence,
                gap=rule_gap,
                unresolved=unresolved,
                ambiguities=ambiguities,
                parameters_sufficient=sufficient,
            )

        if _has_warning(result, "unsupported-aggregate:"):
            return self._build(
                result=result,
                decision=Decision.REJECT,
                band=ConfidenceBand.UNSUPPORTED,
                source=ConfidenceSource.RULES,
                reasons=(
                    "unsupported-aggregate: no approved Phase 1 aggregate was "
                    "requested; a different aggregate was not substituted",
                ),
                intent_score=rule_confidence,
                gap=rule_gap,
                unresolved=True,
                ambiguities=ambiguities,
                parameters_sufficient=False,
            )

        if _has_warning(result, "unsupported-pivot-output-mode:"):
            return self._build(
                result=result,
                decision=Decision.REJECT,
                band=ConfidenceBand.UNSUPPORTED,
                source=ConfidenceSource.RULES,
                reasons=(
                    "unsupported-pivot-output-mode: only summary_table pivot "
                    "output is supported; recipe-only output was not selected",
                ),
                intent_score=rule_confidence,
                gap=rule_gap,
                unresolved=True,
                ambiguities=ambiguities,
                parameters_sufficient=False,
            )

        if _has_warning(result, "operation-negated:"):
            return self._build(
                result=result,
                decision=Decision.CLARIFY,
                band=ConfidenceBand.MEDIUM,
                source=ConfidenceSource.RULES,
                reasons=(
                    "operation-negated: the requested operation is negated and "
                    "must not be executed without explicit confirmation",
                ),
                clarification_kind=ClarificationKind.CONFIRM_INTERPRETATION,
                options=(
                    QuickReply(label="Yes, run it", value="confirm"),
                    QuickReply(label="No, cancel", value="cancel"),
                ),
                intent_score=rule_confidence,
                gap=rule_gap,
                unresolved=True,
                ambiguities=ambiguities,
                parameters_sufficient=False,
            )

        # 2. Resolved rules short-circuit: the model is not consulted. The
        # established ``intent_threshold`` is the acceptance bar for a clean
        # deterministic rule; ``rule_short_circuit`` only marks the strongest
        # band and never blocks a rule that already cleared acceptance.
        if not unresolved:
            threshold = self.config.confidence.intent_threshold
            if rule_confidence >= threshold:
                strong = (
                    rule_confidence >= self.config.confidence.rule_short_circuit
                )
                return self._build(
                    result=result,
                    decision=Decision.PROCEED,
                    band=(
                        ConfidenceBand.HIGH if strong else ConfidenceBand.MEDIUM
                    ),
                    source=ConfidenceSource.RULES,
                    reasons=(
                        f"rules-resolved: '{result.intent.value}' matched with "
                        f"confidence {rule_confidence:.2f} >= {threshold:.2f}; "
                        "semantic fallback was not consulted",
                    ),
                    intent_score=rule_confidence,
                    gap=rule_gap,
                    unresolved=False,
                    ambiguities=ambiguities,
                    parameters_sufficient=True,
                )
            return self._build(
                result=result,
                decision=Decision.CLARIFY,
                band=ConfidenceBand.LOW,
                source=ConfidenceSource.RULES,
                reasons=(
                    f"rules-weaker-than-threshold: confidence {rule_confidence:.2f} "
                    f"< {threshold:.2f}",
                ),
                clarification_kind=ClarificationKind.CONFIRM_INTERPRETATION,
                options=_options(result.intent),
                intent_score=rule_confidence,
                gap=rule_gap,
                unresolved=False,
                ambiguities=ambiguities,
                parameters_sufficient=True,
            )

        # 3. Advisory semantic fallback.
        if not self.config.orchestration.semantic_enabled or self.predictor is None:
            return self._build(
                result=result,
                decision=Decision.CLARIFY,
                band=ConfidenceBand.LOW,
                source=ConfidenceSource.RULES,
                reasons=(
                    "semantic-unavailable: rules did not resolve the query and "
                    "no semantic fallback is configured; nothing was invented",
                ),
                clarification_kind=ClarificationKind.REPHRASE,
                options=_options(None),
                intent_score=rule_confidence,
                gap=rule_gap,
                unresolved=True,
                ambiguities=ambiguities,
                parameters_sufficient=sufficient,
            )

        try:
            prediction = self.predictor.predict(query)
        except (ModelUnavailableError, ModelArtifactError) as exc:
            return self._build(
                result=result,
                decision=Decision.CLARIFY,
                band=ConfidenceBand.LOW,
                source=ConfidenceSource.RULES,
                reasons=(f"semantic-unavailable: {exc.message}",),
                clarification_kind=ClarificationKind.REPHRASE,
                options=_options(None),
                intent_score=rule_confidence,
                gap=rule_gap,
                unresolved=True,
                ambiguities=ambiguities,
                parameters_sufficient=sufficient,
            )

        if prediction is None:
            return self._build(
                result=result,
                decision=Decision.CLARIFY,
                band=ConfidenceBand.LOW,
                source=ConfidenceSource.RULES,
                reasons=("semantic-unavailable: no prediction was produced",),
                clarification_kind=ClarificationKind.REPHRASE,
                options=_options(None),
                intent_score=rule_confidence,
                gap=rule_gap,
                unresolved=True,
                ambiguities=ambiguities,
                parameters_sufficient=sufficient,
            )

        # 4. Future-phase predictions stay blocked even when rules were silent.
        if intent_phase(prediction.intent) > self.config.phase.current_phase:
            return self._build(
                result=result,
                decision=Decision.REJECT,
                band=ConfidenceBand.UNSUPPORTED,
                source=ConfidenceSource.SEMANTIC,
                reasons=(
                    f"phase-gated-model: '{prediction.intent.value}' requires "
                    f"phase {intent_phase(prediction.intent)}; the advisory "
                    "model cannot enable a future phase",
                ),
                intent_score=prediction.calibrated_confidence,
                gap=prediction.top_two_gap,
                unresolved=True,
                ambiguities=ambiguities,
                parameters_sufficient=False,
                model_prediction=prediction,
            )

        if prediction.intent is Intent.UNKNOWN:
            return self._build(
                result=result,
                decision=Decision.REJECT,
                band=ConfidenceBand.UNSUPPORTED,
                source=ConfidenceSource.SEMANTIC,
                reasons=("model-unknown: the advisory model produced no usable intent",),
                intent_score=prediction.calibrated_confidence,
                gap=prediction.top_two_gap,
                unresolved=True,
                ambiguities=ambiguities,
                parameters_sufficient=False,
                model_prediction=prediction,
            )

        if result.intent is not Intent.UNKNOWN and prediction.intent is not result.intent:
            conflict = (
                f"model-conflict: rules='{result.intent.value}', "
                f"model='{prediction.intent.value}'; rules were preserved"
            )
            return self._build(
                result=result,
                decision=Decision.CLARIFY,
                band=ConfidenceBand.CONFLICT,
                source=ConfidenceSource.RULES,
                reasons=(
                    conflict,
                    "conflicting predictions require confirmation; neither was executed",
                ),
                conflicts=(conflict,),
                clarification_kind=ClarificationKind.CONFIRM_INTERPRETATION,
                options=_options(result.intent) + _options(prediction.intent),
                intent_score=rule_confidence,
                gap=rule_gap,
                unresolved=True,
                ambiguities=ambiguities,
                parameters_sufficient=False,
                model_prediction=prediction,
            )

        band = _band(prediction, self.config)
        if band is ConfidenceBand.LOW and (
            prediction.calibrated_confidence
            < self.config.orchestration.reject_threshold
        ):
            return self._build(
                result=result,
                decision=Decision.REJECT,
                band=ConfidenceBand.LOW,
                source=ConfidenceSource.SEMANTIC,
                reasons=(
                    f"low-confidence: calibrated score "
                    f"{prediction.calibrated_confidence:.2f} is below the "
                    f"reject threshold {self.config.orchestration.reject_threshold:.2f}",
                ),
                intent_score=prediction.calibrated_confidence,
                gap=prediction.top_two_gap,
                unresolved=True,
                ambiguities=ambiguities,
                parameters_sufficient=False,
                model_prediction=prediction,
            )

        proposed = prediction.intent
        model_agrees_with_rules = result.intent is proposed
        effective_result = result
        if result.intent is Intent.UNKNOWN:
            effective_result = result.model_copy(
                update={"intent": proposed, "layer": NLULayer.SEMANTIC}
            )
        sufficient_for_proposal = _params_sufficient(effective_result, proposed)
        execution_blocked = _has_execution_blocker(result, ambiguities)

        reasons: list[str] = []
        if band is ConfidenceBand.HIGH:
            reasons.append(
                f"calibrated-high: score {prediction.calibrated_confidence:.2f}, "
                f"gap {prediction.top_two_gap:.2f}"
            )
            if model_agrees_with_rules:
                reasons.append("semantic-confirmed: rules intent was confirmed")
            else:
                reasons.append(
                    "semantic-fallback: rules produced no intent; the model "
                    "proposal is advisory and supplies no parameters"
                )
            if not sufficient_for_proposal:
                reasons.append(
                    "missing-parameters: no column, value, operator or "
                    "aggregate was invented"
                )
            if execution_blocked:
                reasons.append(
                    "step3-evidence: ambiguity or unresolved filter evidence "
                    "was preserved; a calibrated score cannot clear it"
                )
            reasons.append(
                "advisory-only: high confidence on a familiar template does "
                "not by itself authorize execution; confirmation is required"
            )
            return self._build(
                result=effective_result,
                decision=Decision.CLARIFY,
                band=band,
                source=(
                    ConfidenceSource.RULES
                    if model_agrees_with_rules
                    else ConfidenceSource.SEMANTIC
                ),
                reasons=tuple(reasons),
                clarification_kind=(
                    ClarificationKind.MISSING_PARAMETER
                    if not sufficient_for_proposal
                    else ClarificationKind.CONFIRM_INTERPRETATION
                ),
                options=_options(proposed),
                intent_score=prediction.calibrated_confidence,
                gap=prediction.top_two_gap,
                unresolved=not model_agrees_with_rules or execution_blocked,
                ambiguities=ambiguities,
                parameters_sufficient=sufficient_for_proposal,
                model_prediction=prediction,
            )

        if band is ConfidenceBand.MEDIUM:
            return self._build(
                result=effective_result,
                decision=Decision.CLARIFY,
                band=band,
                source=ConfidenceSource.SEMANTIC,
                reasons=(
                    f"calibrated-medium: score {prediction.calibrated_confidence:.2f}; "
                    "confirmation required before any downstream action",
                ),
                clarification_kind=ClarificationKind.CONFIRM_INTERPRETATION,
                options=_options(proposed),
                intent_score=prediction.calibrated_confidence,
                gap=prediction.top_two_gap,
                unresolved=True,
                ambiguities=ambiguities,
                parameters_sufficient=sufficient_for_proposal,
                model_prediction=prediction,
            )

        return self._build(
            result=effective_result,
            decision=Decision.CLARIFY,
            band=ConfidenceBand.LOW,
            source=ConfidenceSource.SEMANTIC,
            reasons=(
                f"calibrated-low: score {prediction.calibrated_confidence:.2f}; "
                "rephrase required before any downstream action",
            ),
            clarification_kind=ClarificationKind.REPHRASE,
            options=_options(None),
            intent_score=prediction.calibrated_confidence,
            gap=prediction.top_two_gap,
            unresolved=True,
            ambiguities=ambiguities,
            parameters_sufficient=sufficient_for_proposal,
            model_prediction=prediction,
        )

    def _build(
        self,
        *,
        result: NLUResult,
        decision: Decision,
        band: ConfidenceBand,
        source: ConfidenceSource,
        reasons: tuple[str, ...],
        intent_score: float,
        gap: float | None,
        unresolved: bool,
        ambiguities: tuple[str, ...],
        parameters_sufficient: bool,
        clarification_kind: ClarificationKind | None = None,
        options: tuple[QuickReply, ...] | None = None,
        conflicts: tuple[str, ...] = (),
        model_prediction: ModelPrediction | None = None,
    ) -> ConfidenceDecision:
        notes: tuple[str, ...] = ()
        if result.warnings:
            notes = notes + tuple(
                f"preserved-warning: {warning}" for warning in result.warnings
            )
        return ConfidenceDecision(
            raw_query=result.raw_query,
            result=result,
            confidence=_confidence_report(
                intent_score=intent_score,
                gap=gap,
                unresolved=unresolved,
                ambiguities=ambiguities,
                parameters_sufficient=parameters_sufficient,
                notes=notes,
            ),
            decision=decision,
            band=band,
            source=source,
            reasons=reasons,
            model_prediction=model_prediction,
            conflicts=conflicts,
            clarification_kind=clarification_kind,
            clarification_options=options or (),
        )


def orchestrate_query(
    query: str,
    *,
    config: AppConfig | None = None,
    predictor: SemanticPredictor | None = None,
) -> ConfidenceDecision:
    """Convenience wrapper for one rules-first orchestration pass."""

    return ConfidenceOrchestrator(config=config, predictor=predictor).orchestrate(
        query
    )


__all__ = ["ConfidenceOrchestrator", "SemanticPredictor", "orchestrate_query"]
