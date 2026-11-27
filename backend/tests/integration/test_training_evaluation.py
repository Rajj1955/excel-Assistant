"""Integration tests for training orchestration and persisted evaluation."""

from __future__ import annotations

import json
from collections import Counter
from pathlib import Path

import pytest

from excel_assistant.config import AppConfig, load_config
from excel_assistant.errors import ModelArtifactError
from excel_assistant.schemas.nlu import Intent
from excel_assistant.schemas.training import IntentEvaluationReport, ModelKind
from excel_assistant.training.artifacts import (
    config_hash,
    model_path,
    report_path,
)
from excel_assistant.training.classifier import (
    EmbeddingIntentModel,
    TfidfIntentModel,
)
from excel_assistant.training.dataset import (
    TRAINING_LABELS,
    IntentDataset,
    IntentExample,
    dataset_path,
    load_intent_dataset,
    probe_dataset_path,
)
from excel_assistant.training.evaluation import (
    evaluate_embedding_artifact,
    evaluate_tfidf_artifact,
    train_embedding_intent_model,
    train_tfidf_intent_model,
)

pytestmark = pytest.mark.integration

LABELS = tuple(sorted(intent.value for intent in TRAINING_LABELS))


@pytest.fixture(scope="module")
def real_dataset() -> IntentDataset:
    return load_intent_dataset(
        dataset_path(load_config()),
        require_all_labels=True,
    )


@pytest.fixture(scope="module")
def real_probe() -> IntentDataset:
    return load_intent_dataset(
        probe_dataset_path(load_config()),
        require_all_labels=True,
    )


def _config(tmp_path: Path) -> AppConfig:
    return load_config(backend_root=tmp_path)


def test_tfidf_training_persists_reproducible_artifacts(
    tmp_path: Path,
    real_dataset: IntentDataset,
    real_probe: IntentDataset,
) -> None:
    config = _config(tmp_path)
    outcome = train_tfidf_intent_model(
        config,
        dataset=real_dataset,
        probe=real_probe,
        run_cross_validation=True,
        persist=True,
    )
    report = outcome.report

    assert outcome.model_file == model_path(
        config, ModelKind.TFIDF_LOGISTIC_REGRESSION
    )
    assert outcome.report_file == report_path(
        config, ModelKind.TFIDF_LOGISTIC_REGRESSION
    )
    assert outcome.model_file is not None and outcome.model_file.is_file()
    assert outcome.report_file is not None and outcome.report_file.is_file()

    assert report.model_kind is ModelKind.TFIDF_LOGISTIC_REGRESSION
    assert report.dataset_hash == real_dataset.fingerprint
    assert report.config_hash == config_hash(config, report.model_kind)
    assert report.seed == 42
    assert report.example_count == 450
    assert report.train_examples == 360
    assert report.test_examples == 90
    assert report.label_distribution == {label: 50 for label in LABELS}
    assert sum(metric.support for metric in report.per_class) == 90
    assert sum(sum(row) for row in report.confusion_matrix) == 90
    assert 0.0 <= report.accuracy <= 1.0
    assert 0.0 <= report.macro_f1 <= 1.0

    assert report.cross_validation is not None
    assert report.cross_validation.folds == 5
    assert sum(
        fold.test_examples for fold in report.cross_validation.per_fold
    ) == 450

    assert report.probe is not None
    assert report.probe.dataset_hash == real_probe.fingerprint
    assert report.probe.example_count == 72
    assert sum(metric.support for metric in report.probe.per_class) == 72

    assert outcome.metadata.dataset_hash == report.dataset_hash
    assert outcome.metadata.config_hash == report.config_hash
    assert outcome.metadata.training_examples == report.train_examples
    assert sum(outcome.metadata.label_distribution.values()) == 360

    persisted = IntentEvaluationReport.model_validate_json(
        outcome.report_file.read_text(encoding="utf-8")
    )
    assert persisted.model_dump(mode="json") == report.model_dump(mode="json")
    assert "NaN" not in outcome.report_file.read_text(encoding="utf-8")

    loaded = TfidfIntentModel.load(outcome.model_file)
    assert loaded.metadata == outcome.metadata
    assert loaded.labels == outcome.model.labels


def test_tfidf_training_is_deterministic(
    tmp_path: Path,
    real_dataset: IntentDataset,
    real_probe: IntentDataset,
) -> None:
    config = _config(tmp_path)
    first = train_tfidf_intent_model(
        config,
        dataset=real_dataset,
        probe=real_probe,
        run_cross_validation=False,
        persist=False,
    )
    second = train_tfidf_intent_model(
        config,
        dataset=real_dataset,
        probe=real_probe,
        run_cross_validation=False,
        persist=False,
    )

    first_payload = first.report.model_dump(mode="json")
    second_payload = second.report.model_dump(mode="json")
    first_payload.pop("generated_at")
    second_payload.pop("generated_at")
    assert first_payload == second_payload

    sample = [example.text for example in real_dataset][:40]
    assert first.model.predict_texts(sample) == second.model.predict_texts(sample)


def test_evaluating_the_saved_artifact_reproduces_the_metrics(
    tmp_path: Path,
    real_dataset: IntentDataset,
    real_probe: IntentDataset,
) -> None:
    config = _config(tmp_path)
    trained = train_tfidf_intent_model(
        config,
        dataset=real_dataset,
        probe=real_probe,
        run_cross_validation=False,
        persist=True,
    )

    rescored = evaluate_tfidf_artifact(
        config,
        dataset=real_dataset,
        probe=real_probe,
        persist=True,
    )

    assert rescored.accuracy == trained.report.accuracy
    assert rescored.macro_f1 == trained.report.macro_f1
    assert rescored.confusion_matrix == trained.report.confusion_matrix
    assert rescored.probe is not None and trained.report.probe is not None
    assert rescored.probe.accuracy == trained.report.probe.accuracy
    assert rescored.cross_validation is None
    assert report_path(config, rescored.model_kind).is_file()


def test_evaluation_rejects_a_different_dataset(
    tmp_path: Path,
    real_dataset: IntentDataset,
    real_probe: IntentDataset,
) -> None:
    config = _config(tmp_path)
    train_tfidf_intent_model(
        config,
        dataset=real_dataset,
        probe=real_probe,
        run_cross_validation=False,
        persist=True,
    )
    altered = IntentDataset(examples=real_dataset.examples[:-1])

    with pytest.raises(ModelArtifactError, match="different dataset") as info:
        evaluate_tfidf_artifact(
            config,
            dataset=altered,
            probe=real_probe,
            persist=False,
        )
    assert info.value.details["artifact_dataset_hash"] == real_dataset.fingerprint
    assert info.value.details["current_dataset_hash"] == altered.fingerprint


def test_evaluation_rejects_a_different_configuration(
    tmp_path: Path,
    real_dataset: IntentDataset,
    real_probe: IntentDataset,
) -> None:
    config = _config(tmp_path)
    train_tfidf_intent_model(
        config,
        dataset=real_dataset,
        probe=real_probe,
        run_cross_validation=False,
        persist=True,
    )
    altered = config.model_copy(
        update={
            "training": config.training.model_copy(update={"seed": 43}),
        }
    )

    with pytest.raises(ModelArtifactError, match="different configuration"):
        evaluate_tfidf_artifact(
            altered,
            dataset=real_dataset,
            probe=real_probe,
            persist=False,
        )


def _fake_embedder(texts):
    import math
    import re

    import numpy as np

    vectors = []
    for text in texts:
        vector = [0.0] * 16
        for token in re.findall(r"[a-z0-9]+", text):
            vector[sum(ord(char) for char in token) % 16] += 1.0
        norm = math.sqrt(sum(value * value for value in vector)) or 1.0
        vectors.append([value / norm for value in vector])
    return np.asarray(vectors)


def _tiny_dataset() -> IntentDataset:
    examples = []
    phrasing = {
        Intent.AGGREGATE: (
            "sum salary",
            "total salary",
            "average salary",
            "count rows",
            "sum revenue",
            "total cost",
        ),
        Intent.FILTER_ROWS: (
            "show employees in IT",
            "filter north customers",
            "list rows above 10",
            "show active orders",
            "find records without manager",
            "only HR employees",
        ),
        Intent.SORT_ROWS: (
            "sort by salary",
            "order by name",
            "rank products by price",
            "top ten by revenue",
            "show highest salary",
            "lowest cost first",
        ),
    }
    for intent, texts in phrasing.items():
        examples.extend(
            IntentExample(text=text, intent=intent) for text in texts
        )
    return IntentDataset(examples=tuple(examples))


def test_embedding_training_persists_and_rescores_with_same_embedder(
    tmp_path: Path,
) -> None:
    config = _config(tmp_path)
    dataset = _tiny_dataset()

    outcome = train_embedding_intent_model(
        config,
        embedder=_fake_embedder,
        dataset=dataset,
        probe=None,
        run_cross_validation=False,
        persist=True,
    )

    assert outcome.model_kind is ModelKind.EMBEDDING_LOGISTIC_REGRESSION
    assert outcome.model_file is not None and outcome.model_file.is_file()
    assert outcome.report.train_examples == 14
    assert outcome.report.test_examples == 4
    assert outcome.report.probe is None
    assert sum(
        metric.support for metric in outcome.report.per_class
    ) == 4

    rescored = evaluate_embedding_artifact(
        config,
        embedder=_fake_embedder,
        dataset=dataset,
        persist=False,
    )
    assert rescored.accuracy == outcome.report.accuracy
    assert rescored.macro_f1 == outcome.report.macro_f1

    restored = EmbeddingIntentModel.load(
        outcome.model_file,
        embedder=_fake_embedder,
        config=config,
    )
    sample = [example.text for example in dataset]
    assert restored.predict_texts(sample) == outcome.model.predict_texts(sample)
    assert Counter(restored.predict_texts(sample)).keys()
