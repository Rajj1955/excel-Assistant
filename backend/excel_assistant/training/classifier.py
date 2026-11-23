"""Offline intent classifiers.

Two interchangeable backends are provided:

* TF-IDF word/character n-grams + multinomial logistic regression.
* Optional sentence-transformer embeddings + logistic regression. The
  transformer itself is never pickled; only the linear classifier and its
  metadata are stored, and the embedder is provided at load time.

Both consume the same normalized text as the rule engine so training and
inference cannot drift.
"""

from __future__ import annotations

from collections.abc import Callable, Sequence
from pathlib import Path
from typing import Any, Protocol

from excel_assistant.config import AppConfig, load_config
from excel_assistant.errors import (
    ModelArtifactError,
    ModelUnavailableError,
    TrainingDataError,
)
from excel_assistant.nlu.preprocessing import preprocess_query
from excel_assistant.schemas.nlu import Intent
from excel_assistant.schemas.training import IntentModelMetadata, ModelKind
from excel_assistant.training.artifacts import ARTIFACT_VERSION
from excel_assistant.training.dataset import IntentExample

Embedder = Callable[[Sequence[str]], Any]


class IntentProbabilityModel(Protocol):
    @property
    def labels(self) -> tuple[Intent, ...]: ...

    @property
    def model_kind(self) -> ModelKind: ...

    def predict_texts(self, texts: Sequence[str]) -> tuple[Intent, ...]: ...

    def probabilities(
        self, texts: Sequence[str]
    ) -> tuple[dict[Intent, float], ...]: ...


def model_text(text: str) -> str:
    """Normalize a query exactly as both training and inference do."""

    return preprocess_query(text).normalized


def _check_examples(
    examples: Sequence[IntentExample],
    *,
    minimum_labels: int = 2,
) -> None:
    if not examples:
        raise TrainingDataError("cannot fit a model without training examples")
    labels = {example.intent for example in examples}
    if len(labels) < minimum_labels:
        raise TrainingDataError(
            "training requires at least two intent labels",
            details={"labels": sorted(label.value for label in labels)},
        )


def build_tfidf_pipeline(config: AppConfig) -> Any:
    """Build the unfitted TF-IDF + logistic-regression pipeline.

    A factory is public so cross-validation can construct a fresh estimator per
    fold without reusing fitted state.
    """

    from sklearn.feature_extraction.text import TfidfVectorizer
    from sklearn.linear_model import LogisticRegression
    from sklearn.pipeline import FeatureUnion, Pipeline

    training = config.training
    return Pipeline(
        steps=[
            (
                "features",
                FeatureUnion(
                    [
                        (
                            "word",
                            TfidfVectorizer(
                                lowercase=False,
                                ngram_range=(1, training.tfidf_ngram_max),
                                min_df=training.tfidf_min_df,
                                max_features=training.tfidf_max_features,
                                sublinear_tf=True,
                                token_pattern=r"(?u)\b\w+\b|[<>=!]+",
                            ),
                        ),
                        (
                            "char",
                            TfidfVectorizer(
                                lowercase=False,
                                analyzer="char_wb",
                                ngram_range=(
                                    training.tfidf_char_ngram_min,
                                    training.tfidf_char_ngram_max,
                                ),
                                min_df=training.tfidf_min_df,
                                max_features=training.tfidf_char_max_features,
                                sublinear_tf=True,
                            ),
                        ),
                    ]
                ),
            ),
            (
                "classifier",
                LogisticRegression(
                    C=training.logistic_c,
                    max_iter=training.logistic_max_iter,
                    random_state=training.seed,
                    class_weight="balanced",
                    solver="lbfgs",
                    n_jobs=1,
                ),
            ),
        ]
    )


def build_logistic_regression(config: AppConfig) -> Any:
    """Build the unfitted logistic regression used for embeddings."""

    from sklearn.linear_model import LogisticRegression

    training = config.training
    return LogisticRegression(
        C=training.logistic_c,
        max_iter=training.logistic_max_iter,
        random_state=training.seed,
        class_weight="balanced",
        solver="lbfgs",
        n_jobs=1,
    )


def sentence_transformer_embedder(
    config: AppConfig,
    *,
    registry: Any | None = None,
) -> Embedder:
    """Build a local-only embedder backed by the process model registry."""

    if registry is None:
        from excel_assistant.runtime.model_registry import ModelRegistry

        registry = ModelRegistry(config)
    model = registry.get_sentence_transformer()

    def embed(texts: Sequence[str]) -> Any:
        return model.encode(
            list(texts),
            batch_size=config.training.embedding_batch_size,
            show_progress_bar=False,
            normalize_embeddings=True,
            convert_to_numpy=True,
        )

    return embed


def _atomic_joblib_dump(payload: Any, path: Path) -> None:
    import joblib

    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(path.name + ".tmp")
    joblib.dump(payload, temporary)
    temporary.replace(path)


def _load_payload(path: Path) -> dict[str, Any]:
    import joblib

    if not path.is_file():
        raise ModelUnavailableError(
            "intent-model",
            str(path),
            hint=(
                "Train it offline with "
                "`python -m excel_assistant.cli train-intent`."
            ),
        )
    try:
        payload = joblib.load(path)
    except Exception as exc:  # artifact boundary: convert to a typed error
        raise ModelArtifactError(
            f"Could not load intent model artifact: {path}",
            details={"path": str(path), "error": str(exc)},
        ) from exc
    if not isinstance(payload, dict):
        raise ModelArtifactError(
            "Intent model artifact must contain a dictionary payload",
            details={"path": str(path), "payload_type": type(payload).__name__},
        )
    if payload.get("artifact_version") != ARTIFACT_VERSION:
        raise ModelArtifactError(
            "Intent model artifact has an unsupported version",
            details={
                "path": str(path),
                "artifact_version": payload.get("artifact_version"),
                "expected": ARTIFACT_VERSION,
            },
        )
    try:
        metadata = IntentModelMetadata.model_validate(payload.get("metadata"))
    except Exception as exc:  # pydantic ValidationError and malformed payloads
        raise ModelArtifactError(
            "Intent model metadata is invalid",
            details={"path": str(path), "error": str(exc)},
        ) from exc
    payload["metadata"] = metadata
    return payload


class TfidfIntentModel:
    """TF-IDF + logistic regression intent classifier."""

    def __init__(self, config: AppConfig | None = None) -> None:
        self._config = config or load_config()
        self._pipeline: Any | None = None
        self._labels: tuple[Intent, ...] = ()
        self.metadata: IntentModelMetadata | None = None

    @property
    def model_kind(self) -> ModelKind:
        return ModelKind.TFIDF_LOGISTIC_REGRESSION

    @property
    def labels(self) -> tuple[Intent, ...]:
        return self._labels

    def _build_pipeline(self) -> Any:
        return build_tfidf_pipeline(self._config)

    def fit(self, examples: Sequence[IntentExample]) -> "TfidfIntentModel":
        _check_examples(examples)
        pipeline = self._build_pipeline()
        texts = [model_text(example.text) for example in examples]
        labels = [example.intent.value for example in examples]
        pipeline.fit(texts, labels)
        self._pipeline = pipeline
        self._labels = tuple(Intent(value) for value in pipeline.classes_)
        return self

    def _ready(self) -> Any:
        if self._pipeline is None:
            raise ModelArtifactError(
                "TF-IDF intent model is not fitted or loaded"
            )
        return self._pipeline

    def predict_texts(self, texts: Sequence[str]) -> tuple[Intent, ...]:
        pipeline = self._ready()
        normalized = [model_text(text) for text in texts]
        predictions = pipeline.predict(normalized)
        return tuple(Intent(value) for value in predictions)

    def probabilities(
        self, texts: Sequence[str]
    ) -> tuple[dict[Intent, float], ...]:
        pipeline = self._ready()
        normalized = [model_text(text) for text in texts]
        matrix = pipeline.predict_proba(normalized)
        return tuple(
            {
                intent: float(row[index])
                for index, intent in enumerate(self._labels)
            }
            for row in matrix
        )

    def predict_examples(
        self, examples: Sequence[IntentExample]
    ) -> tuple[Intent, ...]:
        return self.predict_texts([example.text for example in examples])

    def save(self, path: str | Path, metadata: IntentModelMetadata) -> Path:
        if metadata.model_kind is not self.model_kind:
            raise ModelArtifactError(
                "Metadata model_kind does not match the TF-IDF model",
                details={"metadata": metadata.model_kind.value},
            )
        pipeline = self._ready()
        target = Path(path)
        _atomic_joblib_dump(
            {
                "artifact_version": ARTIFACT_VERSION,
                "metadata": metadata.model_dump(mode="json"),
                "estimator": pipeline,
            },
            target,
        )
        self.metadata = metadata
        return target

    @classmethod
    def load(cls, path: str | Path) -> "TfidfIntentModel":
        payload = _load_payload(Path(path))
        metadata: IntentModelMetadata = payload["metadata"]
        if metadata.model_kind is not ModelKind.TFIDF_LOGISTIC_REGRESSION:
            raise ModelArtifactError(
                "Artifact is not a TF-IDF intent model",
                details={"model_kind": metadata.model_kind.value},
            )
        estimator = payload.get("estimator")
        if estimator is None or not hasattr(estimator, "predict_proba"):
            raise ModelArtifactError(
                "Intent model artifact has no usable estimator",
                details={"path": str(path)},
            )
        model = cls()
        model._pipeline = estimator  # noqa: SLF001 - factory method
        model._labels = metadata.labels  # noqa: SLF001 - factory method
        model.metadata = metadata
        return model


class EmbeddingIntentModel:
    """Sentence-transformer embeddings + logistic regression."""

    def __init__(
        self,
        embedder: Embedder | None = None,
        config: AppConfig | None = None,
    ) -> None:
        self._config = config or load_config()
        self._embedder = embedder
        self._classifier: Any | None = None
        self._labels: tuple[Intent, ...] = ()
        self.metadata: IntentModelMetadata | None = None

    @property
    def model_kind(self) -> ModelKind:
        return ModelKind.EMBEDDING_LOGISTIC_REGRESSION

    @property
    def labels(self) -> tuple[Intent, ...]:
        return self._labels

    def _build_classifier(self) -> Any:
        return build_logistic_regression(self._config)

    def _embed(self, texts: Sequence[str]) -> Any:
        if self._embedder is None:
            raise ModelArtifactError(
                "An embedder is required to use the embedding intent model"
            )
        normalized = [model_text(text) for text in texts]
        return self._embedder(normalized)

    def fit(self, examples: Sequence[IntentExample]) -> "EmbeddingIntentModel":
        _check_examples(examples)
        classifier = self._build_classifier()
        embeddings = self._embed([example.text for example in examples])
        labels = [example.intent.value for example in examples]
        classifier.fit(embeddings, labels)
        self._classifier = classifier
        self._labels = tuple(Intent(value) for value in classifier.classes_)
        return self

    def _ready(self) -> Any:
        if self._classifier is None:
            raise ModelArtifactError(
                "Embedding intent model is not fitted or loaded"
            )
        return self._classifier

    def predict_texts(self, texts: Sequence[str]) -> tuple[Intent, ...]:
        classifier = self._ready()
        embeddings = self._embed(texts)
        return tuple(Intent(value) for value in classifier.predict(embeddings))

    def probabilities(
        self, texts: Sequence[str]
    ) -> tuple[dict[Intent, float], ...]:
        classifier = self._ready()
        embeddings = self._embed(texts)
        matrix = classifier.predict_proba(embeddings)
        return tuple(
            {
                intent: float(row[index])
                for index, intent in enumerate(self._labels)
            }
            for row in matrix
        )

    def predict_examples(
        self, examples: Sequence[IntentExample]
    ) -> tuple[Intent, ...]:
        return self.predict_texts([example.text for example in examples])

    def save(self, path: str | Path, metadata: IntentModelMetadata) -> Path:
        if metadata.model_kind is not self.model_kind:
            raise ModelArtifactError(
                "Metadata model_kind does not match the embedding model",
                details={"metadata": metadata.model_kind.value},
            )
        classifier = self._ready()
        target = Path(path)
        _atomic_joblib_dump(
            {
                "artifact_version": ARTIFACT_VERSION,
                "metadata": metadata.model_dump(mode="json"),
                "estimator": classifier,
            },
            target,
        )
        self.metadata = metadata
        return target

    @classmethod
    def load(
        cls,
        path: str | Path,
        *,
        embedder: Embedder,
        config: AppConfig | None = None,
    ) -> "EmbeddingIntentModel":
        payload = _load_payload(Path(path))
        metadata: IntentModelMetadata = payload["metadata"]
        if metadata.model_kind is not ModelKind.EMBEDDING_LOGISTIC_REGRESSION:
            raise ModelArtifactError(
                "Artifact is not an embedding intent model",
                details={"model_kind": metadata.model_kind.value},
            )
        estimator = payload.get("estimator")
        if estimator is None or not hasattr(estimator, "predict_proba"):
            raise ModelArtifactError(
                "Intent model artifact has no usable estimator",
                details={"path": str(path)},
            )
        model = cls(embedder=embedder, config=config)
        model._classifier = estimator  # noqa: SLF001 - factory method
        model._labels = metadata.labels  # noqa: SLF001 - factory method
        model.metadata = metadata
        return model
