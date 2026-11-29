"""Shared pytest fixtures."""

from __future__ import annotations

from typing import Any

import pytest

from excel_assistant.config import AppConfig, load_config
from excel_assistant.errors import ExcelAssistantError
from excel_assistant.formula.functions import FunctionRegistry, get_default_registry
from excel_assistant.nlu.rules import IntentCandidate, RuleInterpretation
from excel_assistant.schemas.confidence import ModelPrediction
from excel_assistant.schemas.nlu import (
    AggregateFunction,
    Intent,
    NLUResult,
)


@pytest.fixture(scope="session")
def config() -> AppConfig:
    return load_config()


@pytest.fixture(scope="session")
def registry() -> FunctionRegistry:
    return get_default_registry()


@pytest.fixture
def make_prediction():
    """Build an advisory model prediction without loading any ML library."""

    def _make(
        intent: Intent,
        *,
        calibrated: float = 0.95,
        raw: float = 0.70,
        gap: float = 0.60,
        runner_up: Intent | None = Intent.UNKNOWN,
    ) -> ModelPrediction:
        from excel_assistant.schemas.training import ModelKind

        return ModelPrediction(
            intent=intent,
            raw_probability=raw,
            calibrated_confidence=calibrated,
            top_two_gap=gap,
            runner_up=runner_up,
            model_kind=ModelKind.TFIDF_LOGISTIC_REGRESSION,
            temperature=0.44,
        )

    return _make


@pytest.fixture
def make_interpretation():
    """Build a controlled rules interpretation for orchestration tests."""

    def _make(
        intent: Intent,
        *,
        confidence: float = 0.97,
        alternatives: tuple[tuple[Intent, float], ...] = (),
        warnings: tuple[str, ...] = (),
        ambiguities: tuple[str, ...] = (),
        aggregate_function: AggregateFunction | None = None,
        conditions: tuple[Any, ...] = (),
        condition_group: Any = None,
        entities: tuple[Any, ...] = (),
        sorts: tuple[Any, ...] = (),
        pivot: Any = None,
        query: str = "test query",
    ) -> RuleInterpretation:
        candidates = (IntentCandidate(intent=intent, confidence=confidence),)
        candidates += tuple(
            IntentCandidate(intent=other, confidence=score)
            for other, score in alternatives
        )
        result = NLUResult(
            raw_query=query,
            intent=intent,
            aggregate_function=aggregate_function,
            entities=entities,
            conditions=conditions,
            condition_group=condition_group,
            sorts=sorts,
            pivot=pivot,
            warnings=warnings,
        )
        return RuleInterpretation(
            result=result,
            candidates=candidates,
            matched_rule_ids=(),
            ambiguities=ambiguities,
            warnings=warnings,
        )

    return _make


@pytest.fixture
def stub_predictor():
    """Predictor double that records calls and can raise typed errors."""

    class _Stub:
        def __init__(
            self,
            prediction: ModelPrediction | None = None,
            *,
            error: ExcelAssistantError | None = None,
        ) -> None:
            self.prediction = prediction
            self.error = error
            self.calls: list[str] = []

        def predict(self, query: str) -> ModelPrediction | None:
            self.calls.append(query)
            if self.error is not None:
                raise self.error
            return self.prediction

    return _Stub
