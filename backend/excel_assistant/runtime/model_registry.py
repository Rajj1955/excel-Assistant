"""Process-wide model registry.

Models are expensive to load and must never be fetched from the network during
a user query. This registry loads each model at most once, under a lock, and
only when a pipeline stage explicitly asks for it. Missing models raise a
typed :class:`~excel_assistant.errors.ModelUnavailableError` so callers can
fall back to the rule/TF-IDF path.
"""

from __future__ import annotations

import threading
from collections.abc import Callable
from typing import Any

from excel_assistant.config import AppConfig
from excel_assistant.errors import ModelUnavailableError
from excel_assistant.runtime.capabilities import sentence_transformer_cached

SpacyLoader = Callable[[str], Any]
SentenceTransformerLoader = Callable[[str, str], Any]


def default_spacy_loader(model_name: str) -> Any:
    try:
        import spacy
    except ImportError as exc:  # pragma: no cover - depends on environment
        raise ModelUnavailableError(
            "spacy",
            model_name,
            hint="Install the optional NLP extra during setup.",
        ) from exc
    try:
        return spacy.load(model_name)
    except OSError as exc:
        raise ModelUnavailableError(
            "spacy-model",
            model_name,
            hint="Provision the spaCy model during setup; it is never downloaded at runtime.",
        ) from exc


def default_sentence_transformer_loader(model_name: str, device: str) -> Any:
    if not sentence_transformer_cached(model_name):
        raise ModelUnavailableError(
            "sentence-transformer-model",
            model_name,
            hint="Provision the model during setup; runtime loading is local-only.",
        )
    try:
        from sentence_transformers import SentenceTransformer
    except ImportError as exc:  # pragma: no cover - depends on environment
        raise ModelUnavailableError(
            "sentence-transformers",
            model_name,
            hint="Install the optional NLP extra during setup.",
        ) from exc
    return SentenceTransformer(
        model_name,
        device=device,
        local_files_only=True,
    )


class ModelRegistry:
    """Lazy, thread-safe holder for process-lifetime model objects."""

    def __init__(
        self,
        config: AppConfig,
        *,
        spacy_loader: SpacyLoader | None = None,
        sentence_transformer_loader: SentenceTransformerLoader | None = None,
    ) -> None:
        self._config = config
        self._spacy_loader = spacy_loader or default_spacy_loader
        self._st_loader = (
            sentence_transformer_loader or default_sentence_transformer_loader
        )
        self._lock = threading.RLock()
        self._spacy: Any | None = None
        self._sentence_transformer: Any | None = None

    def get_spacy(self) -> Any:
        with self._lock:
            if self._spacy is None:
                self._spacy = self._spacy_loader(self._config.models.spacy_model)
            return self._spacy

    def get_sentence_transformer(self) -> Any:
        with self._lock:
            if self._sentence_transformer is None:
                self._sentence_transformer = self._st_loader(
                    self._config.models.sentence_transformer_model,
                    self._config.models.device,
                )
            return self._sentence_transformer

    def reset(self) -> None:
        """Drop cached models (tests and explicit reloads only)."""

        with self._lock:
            self._spacy = None
            self._sentence_transformer = None

    def status(self) -> dict[str, str]:
        with self._lock:
            return {
                "spacy": "loaded" if self._spacy is not None else "not loaded",
                "sentence_transformer": (
                    "loaded"
                    if self._sentence_transformer is not None
                    else "not loaded"
                ),
            }
