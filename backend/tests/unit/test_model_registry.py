"""Model registry tests: lazy loading, caching, failure paths."""

from __future__ import annotations

import time
from concurrent.futures import ThreadPoolExecutor

import pytest

from excel_assistant.config import AppConfig
from excel_assistant.errors import ModelUnavailableError
from excel_assistant.runtime.model_registry import ModelRegistry

pytestmark = pytest.mark.unit


def test_models_load_lazily_and_once(config: AppConfig) -> None:
    calls: list[str] = []
    sentinel = object()

    def loader(model_name: str) -> object:
        calls.append(model_name)
        return sentinel

    registry = ModelRegistry(config, spacy_loader=loader)
    assert registry.status()["spacy"] == "not loaded"
    assert calls == []

    first = registry.get_spacy()
    second = registry.get_spacy()

    assert first is sentinel
    assert second is sentinel
    assert calls == [config.models.spacy_model]
    assert registry.status()["spacy"] == "loaded"


def test_sentence_transformer_receives_model_and_device(config: AppConfig) -> None:
    seen: list[tuple[str, str]] = []
    sentinel = object()

    def loader(model_name: str, device: str) -> object:
        seen.append((model_name, device))
        return sentinel

    registry = ModelRegistry(config, sentence_transformer_loader=loader)
    assert registry.get_sentence_transformer() is sentinel
    assert seen == [(config.models.sentence_transformer_model, config.models.device)]


def test_missing_model_raises_typed_error(config: AppConfig) -> None:
    def loader(model_name: str) -> object:
        raise ModelUnavailableError("spacy-model", model_name)

    registry = ModelRegistry(config, spacy_loader=loader)
    with pytest.raises(ModelUnavailableError):
        registry.get_spacy()
    assert registry.status()["spacy"] == "not loaded"


def test_reset_allows_reload(config: AppConfig) -> None:
    count = 0

    def loader(model_name: str) -> object:
        nonlocal count
        count += 1
        return object()

    registry = ModelRegistry(config, spacy_loader=loader)
    registry.get_spacy()
    registry.get_spacy()
    assert count == 1

    registry.reset()
    registry.get_spacy()
    assert count == 2


def test_concurrent_first_use_loads_once(config: AppConfig) -> None:
    calls: list[str] = []

    def loader(model_name: str) -> object:
        calls.append(model_name)
        time.sleep(0.02)
        return object()

    registry = ModelRegistry(config, spacy_loader=loader)
    with ThreadPoolExecutor(max_workers=8) as pool:
        results = list(pool.map(lambda _: registry.get_spacy(), range(8)))

    assert len(calls) == 1
    assert all(result is results[0] for result in results)
