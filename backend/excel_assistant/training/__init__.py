"""Offline training and semantic-model evaluation (Step 4).

Importing this package is cheap: scikit-learn, joblib and sentence-transformers
are imported lazily inside the functions that need them. No import performs
network access.
"""

from __future__ import annotations

from excel_assistant.training.artifacts import (
    ARTIFACT_VERSION,
    config_hash,
    model_path,
    report_path,
)
from excel_assistant.training.classifier import (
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
from excel_assistant.training.evaluation import (
    TrainingOutcome,
    cross_validate_embeddings,
    cross_validate_tfidf,
    evaluate_embedding_artifact,
    evaluate_tfidf_artifact,
    train_embedding_intent_model,
    train_tfidf_intent_model,
    write_report,
)

__all__ = [
    "ARTIFACT_VERSION",
    "EmbeddingIntentModel",
    "IntentDataset",
    "IntentExample",
    "TfidfIntentModel",
    "TrainingOutcome",
    "build_logistic_regression",
    "build_tfidf_pipeline",
    "config_hash",
    "cross_validate_embeddings",
    "cross_validate_tfidf",
    "dataset_path",
    "evaluate_embedding_artifact",
    "evaluate_tfidf_artifact",
    "load_intent_dataset",
    "model_path",
    "model_text",
    "probe_dataset_path",
    "report_path",
    "sentence_transformer_embedder",
    "stratified_split",
    "train_embedding_intent_model",
    "train_tfidf_intent_model",
    "write_report",
]
