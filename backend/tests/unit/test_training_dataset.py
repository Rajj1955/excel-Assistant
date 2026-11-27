"""Dataset loading, fingerprinting and deterministic split tests."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from excel_assistant.config import load_config
from excel_assistant.errors import TrainingDataError
from excel_assistant.schemas.nlu import Intent
from excel_assistant.training.dataset import (
    TRAINING_LABELS,
    IntentDataset,
    IntentExample,
    dataset_path,
    load_intent_dataset,
    probe_dataset_path,
    stratified_split,
)

pytestmark = pytest.mark.unit

# JOIN is rules-only and intentionally absent from the frozen semantic corpus.
EXPECTED_LABELS = tuple(sorted(intent.value for intent in TRAINING_LABELS))


def _write_rows(path: Path, rows: list[dict[str, str]]) -> Path:
    path.write_text(
        "\n".join(json.dumps(row, ensure_ascii=False) for row in rows) + "\n",
        encoding="utf-8",
    )
    return path


def test_committed_training_dataset_is_complete() -> None:
    config = load_config()
    dataset = load_intent_dataset(dataset_path(config), require_all_labels=True)

    assert len(dataset) == 450
    assert tuple(label.value for label in dataset.labels) == EXPECTED_LABELS
    assert dataset.distribution == {label: 50 for label in EXPECTED_LABELS}
    assert len(dataset.fingerprint) == 64
    assert dataset.source == str(dataset_path(config))


def test_committed_probe_dataset_is_balanced_and_disjoint() -> None:
    config = load_config()
    training = load_intent_dataset(dataset_path(config), require_all_labels=True)
    probe = load_intent_dataset(probe_dataset_path(config), require_all_labels=True)

    assert len(probe) == 72
    assert probe.distribution == {label: 8 for label in EXPECTED_LABELS}
    assert probe.fingerprint != training.fingerprint

    training_texts = {example.text.casefold() for example in training}
    probe_texts = {example.text.casefold() for example in probe}
    assert training_texts.isdisjoint(probe_texts)


def test_fingerprint_is_order_independent() -> None:
    examples = (
        IntentExample(text="show employees in IT", intent=Intent.FILTER_ROWS),
        IntentExample(text="sum salary", intent=Intent.AGGREGATE),
        IntentExample(text="sort by name", intent=Intent.SORT_ROWS),
    )
    forward = IntentDataset(examples=examples)
    backward = IntentDataset(examples=tuple(reversed(examples)))

    assert forward.fingerprint == backward.fingerprint


def test_fingerprint_changes_when_a_label_changes() -> None:
    first = IntentDataset(
        examples=(IntentExample(text="sum salary", intent=Intent.AGGREGATE),)
    )
    second = IntentDataset(
        examples=(IntentExample(text="sum salary", intent=Intent.UNKNOWN),)
    )

    assert first.fingerprint != second.fingerprint


def test_duplicate_query_is_rejected_case_insensitively(tmp_path: Path) -> None:
    path = _write_rows(
        tmp_path / "dupes.jsonl",
        [
            {"text": "sum salary", "intent": "aggregate"},
            {"text": "  SUM Salary  ", "intent": "filter_rows"},
        ],
    )

    with pytest.raises(TrainingDataError, match="Duplicate query text") as info:
        load_intent_dataset(path)
    assert info.value.details["line"] == 2
    assert info.value.details["previous_intent"] == "aggregate"


def test_unknown_intent_is_rejected(tmp_path: Path) -> None:
    path = _write_rows(
        tmp_path / "unknown.jsonl",
        [{"text": "sum salary", "intent": "teleport_data"}],
    )

    with pytest.raises(TrainingDataError, match="Unknown intent") as info:
        load_intent_dataset(path)
    assert info.value.details["intent"] == "teleport_data"


def test_rules_only_intent_is_rejected_from_a_semantic_dataset(tmp_path: Path) -> None:
    path = _write_rows(
        tmp_path / "rules-only.jsonl",
        [{"text": "inner join Orders with Customers", "intent": "join"}],
    )

    with pytest.raises(TrainingDataError, match="Rules-only intent") as info:
        load_intent_dataset(path)
    assert info.value.details["intent"] == "join"
    assert "join" not in info.value.details["allowed"]


def test_malformed_json_reports_line_number(tmp_path: Path) -> None:
    path = tmp_path / "broken.jsonl"
    path.write_text('{"text": "sum salary", "intent": "aggregate"}\n{broken\n', encoding="utf-8")

    with pytest.raises(TrainingDataError, match="Invalid JSON") as info:
        load_intent_dataset(path)
    assert info.value.details["line"] == 2


def test_missing_file_is_a_typed_error(tmp_path: Path) -> None:
    with pytest.raises(TrainingDataError, match="not found") as info:
        load_intent_dataset(tmp_path / "absent.jsonl")
    assert info.value.details["path"].endswith("absent.jsonl")


def test_every_intent_needs_two_examples(tmp_path: Path) -> None:
    path = _write_rows(
        tmp_path / "thin.jsonl",
        [
            {"text": "sum salary", "intent": "aggregate"},
            {"text": "total salary", "intent": "aggregate"},
            {"text": "show salary", "intent": "filter_rows"},
        ],
    )

    with pytest.raises(TrainingDataError, match="at least two examples") as info:
        load_intent_dataset(path)
    assert info.value.details["counts"] == {"filter_rows": 1}


def test_require_all_labels_reports_missing_intents(tmp_path: Path) -> None:
    path = _write_rows(
        tmp_path / "partial.jsonl",
        [
            {"text": "sum salary", "intent": "aggregate"},
            {"text": "total salary", "intent": "aggregate"},
        ],
    )

    with pytest.raises(TrainingDataError, match="missing required intent") as info:
        load_intent_dataset(path, require_all_labels=True)
    assert "filter_rows" in info.value.details["missing"]
    assert "aggregate" not in info.value.details["missing"]


def test_stratified_split_is_deterministic_and_covers_every_label() -> None:
    config = load_config()
    dataset = load_intent_dataset(dataset_path(config), require_all_labels=True)

    first_train, first_test = stratified_split(
        dataset, test_size=0.2, seed=42
    )
    second_train, second_test = stratified_split(
        dataset, test_size=0.2, seed=42
    )

    assert first_train == second_train
    assert first_test == second_test
    assert len(first_train) == 360
    assert len(first_test) == 90
    assert {example.intent for example in first_train} == set(TRAINING_LABELS)
    assert {example.intent for example in first_test} == set(TRAINING_LABELS)
    assert {example.text for example in first_train}.isdisjoint(
        {example.text for example in first_test}
    )


def test_stratified_split_changes_with_seed() -> None:
    config = load_config()
    dataset = load_intent_dataset(dataset_path(config), require_all_labels=True)

    first_train, _ = stratified_split(dataset, test_size=0.2, seed=42)
    second_train, _ = stratified_split(dataset, test_size=0.2, seed=43)

    assert [example.text for example in first_train] != [
        example.text for example in second_train
    ]


@pytest.mark.parametrize("test_size", [0.0, -0.1, 0.5, 0.9, 1.0])
def test_stratified_split_rejects_invalid_test_size(test_size: float) -> None:
    config = load_config()
    dataset = load_intent_dataset(dataset_path(config), require_all_labels=True)

    with pytest.raises(TrainingDataError, match="test_size"):
        stratified_split(dataset, test_size=test_size, seed=42)
