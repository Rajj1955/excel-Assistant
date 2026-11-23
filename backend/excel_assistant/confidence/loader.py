"""Local-only semantic fallback loader (Step 5).

The model and its calibration profile are loaded lazily, only when the rules
layer has failed to resolve a query. Nothing in this module downloads anything;
missing artefacts surface as :class:`ModelUnavailableError` so the orchestrator
can degrade to rules-only behaviour.
"""

from __future__ import annotations

from typing import Any

from excel_assistant.config import AppConfig, load_config
from excel_assistant.errors import ModelArtifactError, ModelUnavailableError
from excel_assistant.schemas.confidence import CalibrationProfile, ModelPrediction
from excel_assistant.schemas.nlu import Intent
from excel_assistant.schemas.training import ModelKind

from excel_assistant.confidence.artifacts import (
    load_calibration_bundle,
    verify_profile,
)
from excel_assistant.confidence.calibration import temperature_probabilities


def _configured_kind(config: AppConfig) -> ModelKind:
    if config.orchestration.semantic_model == "tfidf":
        return ModelKind.TFIDF_LOGISTIC_REGRESSION
    return ModelKind.EMBEDDING_LOGISTIC_REGRESSION


class SemanticFallback:
    """Load a calibrated Step 4 intent model and produce advisory predictions."""

    def __init__(
        self,
        config: AppConfig | None = None,
        *,
        model_kind: ModelKind | None = None,
        bundle: Any | None = None,
        model: Any | None = None,
    ) -> None:
        self.config = config or load_config()
        self.model_kind = model_kind or _configured_kind(self.config)
        self._bundle = bundle
        self._model = model
        self._profile: CalibrationProfile | None = None

    @property
    def profile(self) -> CalibrationProfile:
        if self._profile is None:
            bundle = self._bundle
            if bundle is None:
                bundle = load_calibration_bundle(self.config)
            profile = bundle.profiles.get(self.model_kind)
            if profile is None:
                raise ModelUnavailableError(
                    "confidence-calibration",
                    self.model_kind.value,
                    hint="Calibrate this model before using semantic fallback.",
                )
            verify_profile(self.config, profile)
            self._profile = profile
        return self._profile

    def available(self) -> bool:
        """Whether the calibrated semantic path can be used right now."""

        try:
            self.profile
            self._get_model()
        except (ModelUnavailableError, ModelArtifactError):
            return False
        return True

    def _get_model(self) -> Any:
        if self._model is not None:
            return self._model
        from excel_assistant.training.artifacts import model_path

        path = model_path(self.config, self.model_kind)
        if not path.is_file():
            # Keep the error path independent of calibration artefact contents.
            raise ModelUnavailableError(
                "intent-model",
                str(path),
                hint="Train the model offline before using semantic fallback.",
            )
        if self.model_kind is ModelKind.TFIDF_LOGISTIC_REGRESSION:
            from excel_assistant.training.classifier import TfidfIntentModel

            self._model = TfidfIntentModel.load(path)
        else:
            from excel_assistant.training.classifier import (
                EmbeddingIntentModel,
                sentence_transformer_embedder,
            )

            self._model = EmbeddingIntentModel.load(
                path,
                embedder=sentence_transformer_embedder(self.config),
                config=self.config,
            )
        return self._model

    def predict(self, query: str) -> ModelPrediction:
        """Return one advisory prediction with calibrated confidence."""

        profile = self.profile
        model = self._get_model()
        distributions = model.probabilities([query])
        if len(distributions) != 1:
            raise ModelArtifactError(
                "Intent model returned an unexpected number of distributions",
                details={"query": query, "count": len(distributions)},
            )
        raw = dict(distributions[0])
        calibrated = temperature_probabilities(raw, profile.temperature)
        ranked = sorted(
            calibrated.items(), key=lambda item: (-item[1], item[0].value)
        )
        intent: Intent = ranked[0][0]
        confidence = ranked[0][1]
        runner_up = ranked[1][0] if len(ranked) > 1 else None
        gap = confidence - ranked[1][1] if len(ranked) > 1 else 1.0
        return ModelPrediction(
            intent=intent,
            raw_probability=float(raw.get(intent, 0.0)),
            calibrated_confidence=confidence,
            top_two_gap=gap,
            runner_up=runner_up,
            model_kind=self.model_kind,
            temperature=profile.temperature,
            notes=(
                "advisory prediction; rules evidence is unchanged",
                f"calibration method: {profile.method.value}",
            ),
        )


__all__ = ["SemanticFallback", "_configured_kind"]
