"""TF-IDF and embedding classifier tests with deterministic fakes."""

from __future__ import annotations

import math
import re
from collections import Counter
from pathlib import Path

import joblib
import numpy as np
import pytest

from excel_assistant.config import load_config
from excel_assistant.errors import ModelArtifactError, ModelUnavailableError
from excel_assistant.schemas.nlu import Intent
from excel_assistant.schemas.training import ModelKind
from excel_assistant.training.artifacts import build_metadata
from excel_assistant.training.classifier import (
    EmbeddingIntentModel,
    TfidfIntentModel,
    model_text,
)
from excel_assistant.training.dataset import IntentExample

pytestmark = pytest.mark.unit

EXAMPLES = (
    IntentExample("sum the salary column", Intent.AGGREGATE),
    IntentExample("total of the salary column", Intent.AGGREGATE),
    IntentExample("average salary by department", Intent.AGGREGATE),
    IntentExample("how many employees are there", Intent.AGGREGATE),
    IntentExample("show employees where department is IT", Intent.FILTER_ROWS),
    IntentExample("list rows with salary above 50000", Intent.FILTER_ROWS),
    IntentExample("filter customers in the north region", Intent.FILTER_ROWS),
    IntentExample("find records without a manager", Intent.FILTER_ROWS),
    IntentExample("sort employees by salary descending", Intent.SORT_ROWS),
    IntentExample("order rows by department", Intent.SORT_ROWS),
    IntentExample("show the top ten by salary", Intent.SORT_ROWS),
    IntentExample("rank products by price ascending", Intent.SORT_ROWS),
)


def _metadata(config, kind: ModelKind, model: object):
    distribution = Counter(example.intent.value for example in EXAMPLES)
    return build_metadata(
        config,
        model_kind=kind,
        dataset_hash="a" * 64,
        labels=getattr(model, "labels"),
        training_examples=len(EXAMPLES),
        label_distribution=dict(sorted(distribution.items())),
    )


def _fake_embedder(texts):
    vectors = []
    for text in texts:
        vector = [0.0] * 12
        for token in re.findall(r"[a-z0-9]+", text):
            vector[sum(ord(char) for char in token) % 12] += 1.0
        norm = math.sqrt(sum(value * value for value in vector)) or 1.0
        vectors.append([value / norm for value in vector])
    return np.asarray(vectors)


def test_model_text_uses_the_shared_normalizer() -> None:
    assert model_text("DON'T sum salary") == "do not sum salary"


def test_tfidf_fit_predicts_labels_and_probabilities() -> None:
    model = TfidfIntentModel(load_config()).fit(EXAMPLES)

    predictions = model.predict_texts(
        ["sum salary", "show employees in IT", "sort by salary"]
    )
    probabilities = model.probabilities(
        ["sum salary", "show employees in IT", "sort by salary"]
    )

    assert set(model.labels) == {example.intent for example in EXAMPLES}
    assert all(intent in model.labels for intent in predictions)
    assert len(probabilities) == 3
    for row in probabilities:
        assert set(row) == set(model.labels)
        assert math.isclose(sum(row.values()), 1.0, rel_tol=1e-6)


def test_tfidf_predicts_its_training_phrases() -> None:
    model = TfidfIntentModel(load_config()).fit(EXAMPLES)

    predictions = model.predict_examples(EXAMPLES)

    assert predictions == tuple(example.intent for example in EXAMPLES)


def test_tfidf_save_load_round_trip(tmp_path: Path) -> None:
    config = load_config(backend_root=tmp_path)
    model = TfidfIntentModel(config).fit(EXAMPLES)
    path = tmp_path / "models" / "intent_tfidf.joblib"
    path.parent.mkdir(parents=True, exist_ok=True)

    model.save(path, _metadata(config, ModelKind.TFIDF_LOGISTIC_REGRESSION, model))
    restored = TfidfIntentModel.load(path)

    probes = ["sum salary", "filter north customers", "rank by price"]
    assert restored.predict_texts(probes) == model.predict_texts(probes)
    assert restored.labels == model.labels
    assert restored.metadata is not None
    assert restored.metadata.dataset_hash == "a" * 64
    assert path.is_file()


def test_tfidf_rejects_metadata_for_another_model_kind(tmp_path: Path) -> None:
    config = load_config(backend_root=tmp_path)
    model = TfidfIntentModel(config).fit(EXAMPLES)
    metadata = _metadata(
        config, ModelKind.EMBEDDING_LOGISTIC_REGRESSION, model
    )

    with pytest.raises(ModelArtifactError, match="model_kind"):
        model.save(tmp_path / "wrong.joblib", metadata)


def test_tfidf_load_missing_artifact_is_model_unavailable(tmp_path: Path) -> None:
    with pytest.raises(ModelUnavailableError, match="not available"):
        TfidfIntentModel.load(tmp_path / "absent.joblib")


def test_tfidf_load_rejects_unsupported_artifact_version(tmp_path: Path) -> None:
    config = load_config(backend_root=tmp_path)
    model = TfidfIntentModel(config).fit(EXAMPLES)
    metadata = _metadata(config, ModelKind.TFIDF_LOGISTIC_REGRESSION, model)
    path = tmp_path / "old.joblib"
    joblib.dump(
        {
            "artifact_version": 999,
            "metadata": metadata.model_dump(mode="json"),
            "estimator": model,
        },
        path,
    )

    with pytest.raises(ModelArtifactError, match="unsupported version") as info:
        TfidfIntentModel.load(path)
    assert info.value.details["expected"] == 1


def test_tfidf_load_rejects_non_dictionary_payload(tmp_path: Path) -> None:
    path = tmp_path / "list.joblib"
    joblib.dump([1, 2, 3], path)

    with pytest.raises(ModelArtifactError, match="dictionary payload"):
        TfidfIntentModel.load(path)


def test_tfidf_unfitted_model_refuses_prediction() -> None:
    model = TfidfIntentModel(load_config())

    with pytest.raises(ModelArtifactError, match="not fitted"):
        model.predict_texts(["sum salary"])


def test_embedding_model_requires_an_embedder(tmp_path: Path) -> None:
    config = load_config(backend_root=tmp_path)
    model = EmbeddingIntentModel(config=config)

    with pytest.raises(ModelArtifactError, match="embedder is required"):
        model.fit(EXAMPLES)


def test_embedding_fit_save_load_round_trip(tmp_path: Path) -> None:
    config = load_config(backend_root=tmp_path)
    model = EmbeddingIntentModel(
        embedder=_fake_embedder, config=config
    ).fit(EXAMPLES)
    path = tmp_path / "models" / "intent_embedding.joblib"

    model.save(
        path,
        _metadata(config, ModelKind.EMBEDDING_LOGISTIC_REGRESSION, model),
    )
    restored = EmbeddingIntentModel.load(
        path,
        embedder=_fake_embedder,
        config=config,
    )

    probes = ["sum salary", "filter north customers", "rank by price"]
    assert restored.predict_texts(probes) == model.predict_texts(probes)
    assert restored.labels == model.labels

    probabilities = restored.probabilities(probes)
    for row in probabilities:
        assert math.isclose(sum(row.values()), 1.0, rel_tol=1e-6)


def test_embedding_load_requires_the_same_embedder_shape(tmp_path: Path) -> None:
    config = load_config(backend_root=tmp_path)
    model = EmbeddingIntentModel(
        embedder=_fake_embedder, config=config
    ).fit(EXAMPLES)
    path = tmp_path / "intent_embedding.joblib"
    model.save(
        path,
        _metadata(config, ModelKind.EMBEDDING_LOGISTIC_REGRESSION, model),
    )

    def broken_embedder(texts):
        return np.zeros((len(texts), 3))

    with pytest.raises(ValueError, match="features"):
        EmbeddingIntentModel.load(
            path,
            embedder=broken_embedder,
            config=config,
        ).predict_texts(["sum salary"])
