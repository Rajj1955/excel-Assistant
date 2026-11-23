"""Artifact paths, hashes and reproducibility metadata."""

from __future__ import annotations

import hashlib
import json
from datetime import datetime, timezone
from importlib.metadata import PackageNotFoundError, version
from pathlib import Path
from typing import Any

from excel_assistant import __version__
from excel_assistant.config import AppConfig
from excel_assistant.schemas.nlu import Intent
from excel_assistant.schemas.training import IntentModelMetadata, ModelKind

ARTIFACT_VERSION = 1


def utc_now_iso() -> str:
    return (
        datetime.now(timezone.utc)
        .isoformat(timespec="seconds")
        .replace("+00:00", "Z")
    )


def sha256_json(payload: Any) -> str:
    canonical = json.dumps(
        payload,
        ensure_ascii=False,
        sort_keys=True,
        separators=(",", ":"),
    )
    return hashlib.sha256(canonical.encode("utf-8")).hexdigest()


def feature_config(config: AppConfig, model_kind: ModelKind) -> dict[str, Any]:
    training = config.training
    if model_kind is ModelKind.TFIDF_LOGISTIC_REGRESSION:
        return {
            "preprocessor": "nlu.preprocess_query.normalized",
            "word_token_pattern": r"(?u)\b\w+\b|[<>=!]+",
            "word_ngram_max": training.tfidf_ngram_max,
            "char_analyzer": "char_wb",
            "char_ngram_min": training.tfidf_char_ngram_min,
            "char_ngram_max": training.tfidf_char_ngram_max,
            "char_max_features": training.tfidf_char_max_features,
            "min_df": training.tfidf_min_df,
            "max_features": training.tfidf_max_features,
            "sublinear_tf": True,
            "logistic_c": training.logistic_c,
            "logistic_max_iter": training.logistic_max_iter,
            "class_weight": "balanced",
            "solver": "lbfgs",
        }
    return {
        "preprocessor": "nlu.preprocess_query.normalized",
        "base_model": config.models.sentence_transformer_model,
        "device": config.models.device,
        "batch_size": training.embedding_batch_size,
        "normalize_embeddings": True,
        "logistic_c": training.logistic_c,
        "logistic_max_iter": training.logistic_max_iter,
        "class_weight": "balanced",
        "solver": "lbfgs",
    }


def config_hash(config: AppConfig, model_kind: ModelKind) -> str:
    return sha256_json(
        {
            "model_kind": model_kind.value,
            "seed": config.training.seed,
            "test_size": config.training.test_size,
            "cv_folds": config.training.cv_folds,
            "feature_config": feature_config(config, model_kind),
        }
    )


def model_path(config: AppConfig, model_kind: ModelKind) -> Path:
    filename = (
        config.training.tfidf_model_file
        if model_kind is ModelKind.TFIDF_LOGISTIC_REGRESSION
        else config.training.embedding_model_file
    )
    return config.paths.models_dir / filename


def report_path(config: AppConfig, model_kind: ModelKind) -> Path:
    return (
        config.paths.reports_dir
        / f"{model_kind.value}_evaluation.json"
    )


def library_versions() -> dict[str, str]:
    versions = {"excel-assistant": __version__}
    for distribution in ("scikit-learn", "joblib", "numpy", "pydantic"):
        try:
            versions[distribution] = version(distribution)
        except PackageNotFoundError:  # pragma: no cover - environment specific
            versions[distribution] = "not installed"
    return versions


def build_metadata(
    config: AppConfig,
    *,
    model_kind: ModelKind,
    dataset_hash: str,
    labels: tuple[Intent, ...],
    training_examples: int,
    label_distribution: dict[str, int],
    notes: tuple[str, ...] = (),
) -> IntentModelMetadata:
    return IntentModelMetadata(
        artifact_version=ARTIFACT_VERSION,
        model_kind=model_kind,
        dataset_hash=dataset_hash,
        config_hash=config_hash(config, model_kind),
        seed=config.training.seed,
        trained_at=utc_now_iso(),
        labels=labels,
        training_examples=training_examples,
        label_distribution=label_distribution,
        library_versions=library_versions(),
        feature_config=feature_config(config, model_kind),
        notes=notes,
    )
