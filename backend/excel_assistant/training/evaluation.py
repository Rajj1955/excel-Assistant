"""Training orchestration and reproducible evaluation.

The evaluation is deliberately not part of the query path. Models are trained
only when an operator runs the CLI (or calls these functions explicitly), so
application startup stays cheap and offline-safe.

Every artefact carries the dataset hash, configuration hash and seed. The
``evaluate`` functions refuse to score an artefact against a dataset or
configuration that does not match the one it was trained with.
"""

from __future__ import annotations

import json
import statistics
from collections import Counter
from collections.abc import Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from excel_assistant.config import AppConfig, load_config
from excel_assistant.errors import ModelArtifactError, TrainingDataError
from excel_assistant.schemas.nlu import Intent
from excel_assistant.schemas.training import (
    CrossValidationMetrics,
    FoldMetrics,
    IntentClassMetrics,
    IntentEvaluationReport,
    IntentModelMetadata,
    ModelKind,
    ProbeEvaluation,
)
from excel_assistant.training.artifacts import (
    build_metadata,
    config_hash,
    model_path,
    report_path,
    utc_now_iso,
)
from excel_assistant.training.classifier import (
    Embedder,
    EmbeddingIntentModel,
    TfidfIntentModel,
    build_logistic_regression,
    build_tfidf_pipeline,
    model_text,
    sentence_transformer_embedder,
)
from excel_assistant.training.dataset import (
    IntentDataset,
    IntentExample,
    dataset_path,
    load_intent_dataset,
    probe_dataset_path,
    stratified_split,
)

Intents = tuple[Intent, ...]

_TRAINING_NOTE = (
    "Training queries are template-generated; the probe set is handcrafted "
    "and disjoint from the training vocabulary."
)
_RULES_NOTE = (
    "Rules remain the first-pass layer. This model is evaluation-only in "
    "Step 4 and is not consulted by interpret_query yet."
)


@dataclass(frozen=True)
class TrainingOutcome:
    """A fitted model together with its persisted artefacts."""

    model_kind: ModelKind
    model: TfidfIntentModel | EmbeddingIntentModel
    metadata: IntentModelMetadata
    report: IntentEvaluationReport
    model_file: Path | None
    report_file: Path | None


@dataclass(frozen=True)
class _MetricBundle:
    accuracy: float
    macro_f1: float
    weighted_f1: float
    per_class: tuple[IntentClassMetrics, ...]
    confusion_matrix: tuple[tuple[int, ...], ...]


def _sorted_labels(intents: Sequence[Intent]) -> Intents:
    return tuple(sorted(set(intents), key=lambda intent: intent.value))


def _metrics(
    truth: Sequence[Intent],
    predicted: Sequence[Intent],
    labels: Intents,
) -> _MetricBundle:
    from sklearn.metrics import (
        accuracy_score,
        confusion_matrix,
        f1_score,
        precision_recall_fscore_support,
    )

    if len(truth) != len(predicted):
        raise TrainingDataError(
            "truth and prediction lengths differ",
            details={"truth": len(truth), "predicted": len(predicted)},
        )
    truth_values = [intent.value for intent in truth]
    predicted_values = [intent.value for intent in predicted]
    label_values = [intent.value for intent in labels]

    precision, recall, f1, support = precision_recall_fscore_support(
        truth_values,
        predicted_values,
        labels=label_values,
        zero_division=0,
    )
    matrix = confusion_matrix(
        truth_values,
        predicted_values,
        labels=label_values,
    )

    per_class = tuple(
        IntentClassMetrics(
            intent=intent,
            precision=float(precision[index]),
            recall=float(recall[index]),
            f1=float(f1[index]),
            support=int(support[index]),
        )
        for index, intent in enumerate(labels)
    )
    return _MetricBundle(
        accuracy=float(accuracy_score(truth_values, predicted_values)),
        macro_f1=float(
            f1_score(truth_values, predicted_values, average="macro", zero_division=0)
        ),
        weighted_f1=float(
            f1_score(
                truth_values,
                predicted_values,
                average="weighted",
                zero_division=0,
            )
        ),
        per_class=per_class,
        confusion_matrix=tuple(tuple(int(value) for value in row) for row in matrix),
    )


def _cross_validation_metrics(
    *,
    accuracies: Sequence[float],
    macro_f1_scores: Sequence[float],
    test_examples: Sequence[int],
    seed: int,
) -> CrossValidationMetrics:
    accuracies = [float(value) for value in accuracies]
    macro_f1_scores = [float(value) for value in macro_f1_scores]
    test_examples = [int(value) for value in test_examples]
    if (
        not accuracies
        or len(accuracies) != len(macro_f1_scores)
        or len(accuracies) != len(test_examples)
    ):
        raise TrainingDataError("cross-validation produced inconsistent folds")
    count = len(accuracies)
    return CrossValidationMetrics(
        folds=count,
        seed=seed,
        accuracy_mean=statistics.fmean(accuracies),
        accuracy_std=statistics.stdev(accuracies) if count > 1 else 0.0,
        macro_f1_mean=statistics.fmean(macro_f1_scores),
        macro_f1_std=statistics.stdev(macro_f1_scores) if count > 1 else 0.0,
        per_fold=tuple(
            FoldMetrics(
                fold=index + 1,
                accuracy=float(accuracies[index]),
                macro_f1=float(macro_f1_scores[index]),
                test_examples=int(test_examples[index]),
            )
            for index in range(count)
        ),
    )


def cross_validate_tfidf(
    config: AppConfig,
    examples: Sequence[IntentExample],
) -> CrossValidationMetrics:
    """Stratified cross-validation with a freshly built pipeline per fold."""

    from sklearn.model_selection import StratifiedKFold, cross_validate

    if len(examples) < config.training.cv_folds * 2:
        raise TrainingDataError(
            "not enough examples for the requested number of folds",
            details={
                "examples": len(examples),
                "folds": config.training.cv_folds,
            },
        )
    texts = [model_text(example.text) for example in examples]
    labels = [example.intent.value for example in examples]
    splitter = StratifiedKFold(
        n_splits=config.training.cv_folds,
        shuffle=True,
        random_state=config.training.seed,
    )
    results = cross_validate(
        build_tfidf_pipeline(config),
        texts,
        labels,
        cv=splitter.split(texts, labels),
        scoring={
            "accuracy": "accuracy",
            "macro_f1": "f1_macro",
        },
        n_jobs=1,
        error_score="raise",
    )
    test_counts = [
        len(test_indices) for _, test_indices in splitter.split(texts, labels)
    ]
    return _cross_validation_metrics(
        accuracies=results["test_accuracy"],
        macro_f1_scores=results["test_macro_f1"],
        test_examples=test_counts,
        seed=config.training.seed,
    )


def cross_validate_embeddings(
    config: AppConfig,
    examples: Sequence[IntentExample],
    embedder: Embedder,
) -> CrossValidationMetrics:
    """Embed once, then cross-validate only the linear classifier."""

    import numpy as np
    from sklearn.metrics import accuracy_score, f1_score
    from sklearn.model_selection import StratifiedKFold

    folds = config.training.cv_folds
    if len(examples) < folds * 2:
        raise TrainingDataError(
            "not enough examples for the requested number of folds",
            details={"examples": len(examples), "folds": folds},
        )
    texts = [model_text(example.text) for example in examples]
    labels = [example.intent.value for example in examples]
    embeddings = np.asarray(embedder(texts))
    if embeddings.shape[0] != len(examples):
        raise TrainingDataError(
            "embedder returned a different number of vectors",
            details={
                "examples": len(examples),
                "vectors": int(embeddings.shape[0]),
            },
        )

    splitter = StratifiedKFold(
        n_splits=folds,
        shuffle=True,
        random_state=config.training.seed,
    )
    accuracies: list[float] = []
    macro_f1_scores: list[float] = []
    test_counts: list[int] = []
    for train_indices, test_indices in splitter.split(embeddings, labels):
        classifier = build_logistic_regression(config)
        classifier.fit(
            embeddings[train_indices],
            [labels[index] for index in train_indices],
        )
        predictions = classifier.predict(embeddings[test_indices])
        truth = [labels[index] for index in test_indices]
        accuracies.append(float(accuracy_score(truth, predictions)))
        macro_f1_scores.append(
            float(f1_score(truth, predictions, average="macro", zero_division=0))
        )
        test_counts.append(len(test_indices))

    return _cross_validation_metrics(
        accuracies=accuracies,
        macro_f1_scores=macro_f1_scores,
        test_examples=test_counts,
        seed=config.training.seed,
    )


def _probe_evaluation(
    model: TfidfIntentModel | EmbeddingIntentModel,
    probe: IntentDataset | None,
) -> ProbeEvaluation | None:
    if probe is None or not len(probe):
        return None
    labels = _sorted_labels(probe.labels)
    predictions = model.predict_examples(probe.examples)
    bundle = _metrics(
        [example.intent for example in probe],
        predictions,
        labels,
    )
    return ProbeEvaluation(
        dataset_hash=probe.fingerprint,
        labels=labels,
        example_count=len(probe),
        accuracy=bundle.accuracy,
        macro_f1=bundle.macro_f1,
        weighted_f1=bundle.weighted_f1,
        per_class=bundle.per_class,
        confusion_matrix=bundle.confusion_matrix,
        notes=("Handcrafted paraphrases, never used for fitting.",),
    )


def _build_report(
    config: AppConfig,
    *,
    model_kind: ModelKind,
    dataset: IntentDataset,
    train: Sequence[IntentExample],
    test: Sequence[IntentExample],
    predictions: Sequence[Intent],
    cross_validation: CrossValidationMetrics | None,
    probe: ProbeEvaluation | None,
    notes: Sequence[str],
) -> IntentEvaluationReport:
    labels = _sorted_labels(dataset.labels)
    truth = [example.intent for example in test]
    bundle = _metrics(truth, predictions, labels)
    return IntentEvaluationReport(
        model_kind=model_kind,
        dataset_hash=dataset.fingerprint,
        config_hash=config_hash(config, model_kind),
        seed=config.training.seed,
        generated_at=utc_now_iso(),
        labels=labels,
        example_count=len(dataset),
        train_examples=len(train),
        test_examples=len(test),
        label_distribution=dict(sorted(dataset.distribution.items())),
        accuracy=bundle.accuracy,
        macro_f1=bundle.macro_f1,
        weighted_f1=bundle.weighted_f1,
        per_class=bundle.per_class,
        confusion_matrix=bundle.confusion_matrix,
        cross_validation=cross_validation,
        probe=probe,
        notes=tuple(notes),
    )


def _atomic_json_write(payload: Any, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(path.name + ".tmp")
    temporary.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
        newline="\n",
    )
    temporary.replace(path)


def write_report(report: IntentEvaluationReport, path: str | Path) -> Path:
    target = Path(path)
    _atomic_json_write(report.model_dump(mode="json"), target)
    return target


def _resolve_dataset(
    config: AppConfig,
    dataset: IntentDataset | None,
) -> IntentDataset:
    if dataset is not None:
        return dataset
    return load_intent_dataset(
        dataset_path(config),
        require_all_labels=True,
    )


def _resolve_probe(
    config: AppConfig,
    probe: IntentDataset | None,
) -> IntentDataset | None:
    if probe is not None:
        return probe
    path = probe_dataset_path(config)
    if not path.is_file():
        return None
    return load_intent_dataset(path, require_all_labels=True)


def train_tfidf_intent_model(
    config: AppConfig | None = None,
    *,
    dataset: IntentDataset | None = None,
    probe: IntentDataset | None = None,
    run_cross_validation: bool = True,
    persist: bool = True,
) -> TrainingOutcome:
    """Fit, evaluate and (optionally) persist the TF-IDF model."""

    config = config or load_config()
    data = _resolve_dataset(config, dataset)
    probe_data = _resolve_probe(config, probe)
    train, test = stratified_split(
        data,
        test_size=config.training.test_size,
        seed=config.training.seed,
    )

    model = TfidfIntentModel(config).fit(train)
    predictions = model.predict_examples(test)
    cv = cross_validate_tfidf(config, train + test) if run_cross_validation else None
    report = _build_report(
        config,
        model_kind=model.model_kind,
        dataset=data,
        train=train,
        test=test,
        predictions=predictions,
        cross_validation=cv,
        probe=_probe_evaluation(model, probe_data),
        notes=(_TRAINING_NOTE, _RULES_NOTE),
    )
    metadata = build_metadata(
        config,
        model_kind=model.model_kind,
        dataset_hash=data.fingerprint,
        labels=model.labels,
        training_examples=len(train),
        label_distribution={
            intent.value: count
            for intent, count in sorted(
                Counter(example.intent for example in train).items(),
                key=lambda item: item[0].value,
            )
        },
        notes=(_TRAINING_NOTE,),
    )

    saved_model: Path | None = None
    saved_report: Path | None = None
    if persist:
        saved_model = model.save(
            model_path(config, model.model_kind),
            metadata,
        )
        saved_report = write_report(
            report,
            report_path(config, model.model_kind),
        )
    return TrainingOutcome(
        model_kind=model.model_kind,
        model=model,
        metadata=metadata,
        report=report,
        model_file=saved_model,
        report_file=saved_report,
    )


def train_embedding_intent_model(
    config: AppConfig | None = None,
    *,
    embedder: Embedder | None = None,
    dataset: IntentDataset | None = None,
    probe: IntentDataset | None = None,
    run_cross_validation: bool = True,
    persist: bool = True,
) -> TrainingOutcome:
    """Fit, evaluate and (optionally) persist the embedding model.

    The transformer itself is never persisted; only the logistic regression is
    stored, and the same local embedder must be supplied when loading it.
    """

    config = config or load_config()
    embedder = embedder or sentence_transformer_embedder(config)
    data = _resolve_dataset(config, dataset)
    probe_data = _resolve_probe(config, probe)
    train, test = stratified_split(
        data,
        test_size=config.training.test_size,
        seed=config.training.seed,
    )

    model = EmbeddingIntentModel(embedder=embedder, config=config).fit(train)
    predictions = model.predict_examples(test)
    cv = (
        cross_validate_embeddings(config, train + test, embedder)
        if run_cross_validation
        else None
    )
    report = _build_report(
        config,
        model_kind=model.model_kind,
        dataset=data,
        train=train,
        test=test,
        predictions=predictions,
        cross_validation=cv,
        probe=_probe_evaluation(model, probe_data),
        notes=(_TRAINING_NOTE, _RULES_NOTE),
    )
    metadata = build_metadata(
        config,
        model_kind=model.model_kind,
        dataset_hash=data.fingerprint,
        labels=model.labels,
        training_examples=len(train),
        label_distribution={
            intent.value: count
            for intent, count in sorted(
                Counter(example.intent for example in train).items(),
                key=lambda item: item[0].value,
            )
        },
        notes=(_TRAINING_NOTE,),
    )

    saved_model: Path | None = None
    saved_report: Path | None = None
    if persist:
        saved_model = model.save(
            model_path(config, model.model_kind),
            metadata,
        )
        saved_report = write_report(
            report,
            report_path(config, model.model_kind),
        )
    return TrainingOutcome(
        model_kind=model.model_kind,
        model=model,
        metadata=metadata,
        report=report,
        model_file=saved_model,
        report_file=saved_report,
    )


def _check_artifact_matches(
    config: AppConfig,
    metadata: IntentModelMetadata,
    dataset: IntentDataset,
) -> None:
    expected_config = config_hash(config, metadata.model_kind)
    if metadata.config_hash != expected_config:
        raise ModelArtifactError(
            "Model artefact was trained with a different configuration",
            details={
                "artifact_config_hash": metadata.config_hash,
                "current_config_hash": expected_config,
                "hint": "Retrain the model or restore the training configuration.",
            },
        )
    if metadata.dataset_hash != dataset.fingerprint:
        raise ModelArtifactError(
            "Model artefact was trained on a different dataset",
            details={
                "artifact_dataset_hash": metadata.dataset_hash,
                "current_dataset_hash": dataset.fingerprint,
                "hint": "Retrain the model or use the original dataset.",
            },
        )


def evaluate_tfidf_artifact(
    config: AppConfig | None = None,
    *,
    dataset: IntentDataset | None = None,
    probe: IntentDataset | None = None,
    persist: bool = True,
) -> IntentEvaluationReport:
    """Re-score a persisted TF-IDF artefact on its deterministic test split."""

    config = config or load_config()
    kind = ModelKind.TFIDF_LOGISTIC_REGRESSION
    model = TfidfIntentModel.load(model_path(config, kind))
    if model.metadata is None:  # pragma: no cover - load always sets it
        raise ModelArtifactError("Loaded model has no metadata")
    data = _resolve_dataset(config, dataset)
    _check_artifact_matches(config, model.metadata, data)
    probe_data = _resolve_probe(config, probe)
    train, test = stratified_split(
        data,
        test_size=config.training.test_size,
        seed=config.training.seed,
    )
    report = _build_report(
        config,
        model_kind=kind,
        dataset=data,
        train=train,
        test=test,
        predictions=model.predict_examples(test),
        cross_validation=None,
        probe=_probe_evaluation(model, probe_data),
        notes=(
            _TRAINING_NOTE,
            "Loaded artefact re-scored on its original deterministic test split.",
        ),
    )
    if persist:
        write_report(report, report_path(config, kind))
    return report


def evaluate_embedding_artifact(
    config: AppConfig | None = None,
    *,
    embedder: Embedder | None = None,
    dataset: IntentDataset | None = None,
    probe: IntentDataset | None = None,
    persist: bool = True,
) -> IntentEvaluationReport:
    """Re-score a persisted embedding artefact with a local embedder."""

    config = config or load_config()
    kind = ModelKind.EMBEDDING_LOGISTIC_REGRESSION
    embedder = embedder or sentence_transformer_embedder(config)
    model = EmbeddingIntentModel.load(
        model_path(config, kind),
        embedder=embedder,
        config=config,
    )
    if model.metadata is None:  # pragma: no cover - load always sets it
        raise ModelArtifactError("Loaded model has no metadata")
    data = _resolve_dataset(config, dataset)
    _check_artifact_matches(config, model.metadata, data)
    probe_data = _resolve_probe(config, probe)
    train, test = stratified_split(
        data,
        test_size=config.training.test_size,
        seed=config.training.seed,
    )
    report = _build_report(
        config,
        model_kind=kind,
        dataset=data,
        train=train,
        test=test,
        predictions=model.predict_examples(test),
        cross_validation=None,
        probe=_probe_evaluation(model, probe_data),
        notes=(
            _TRAINING_NOTE,
            "Loaded artefact re-scored on its original deterministic test split.",
        ),
    )
    if persist:
        write_report(report, report_path(config, kind))
    return report
