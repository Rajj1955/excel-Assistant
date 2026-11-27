"""Labeled intent dataset loading, hashing and deterministic splitting."""

from __future__ import annotations

import hashlib
import json
from collections import Counter
from dataclasses import dataclass
from pathlib import Path
from typing import Iterator

from excel_assistant.config import AppConfig
from excel_assistant.errors import TrainingDataError
from excel_assistant.schemas.nlu import Intent

# ``JOIN`` is a rules-only Phase 2 intent. The committed semantic training and
# probe corpora (and their frozen model artifacts) predate it, so it is not a
# required dataset label. The rules engine can recognise and execute joins
# without retraining or mutating those artifacts.
RULES_ONLY_INTENTS: frozenset[Intent] = frozenset({Intent.JOIN})
TRAINING_LABELS: tuple[Intent, ...] = tuple(
    intent for intent in Intent if intent not in RULES_ONLY_INTENTS
)


@dataclass(frozen=True)
class IntentExample:
    """One labeled natural-language query."""

    text: str
    intent: Intent

    def __post_init__(self) -> None:
        if not self.text.strip():
            raise TrainingDataError("training example text must not be empty")
        object.__setattr__(self, "text", self.text.strip())


@dataclass(frozen=True)
class IntentDataset:
    """Immutable, fingerprinted dataset."""

    examples: tuple[IntentExample, ...]
    source: str | None = None

    def __post_init__(self) -> None:
        if not self.examples:
            raise TrainingDataError("dataset must contain at least one example")

    def __len__(self) -> int:
        return len(self.examples)

    def __iter__(self) -> Iterator[IntentExample]:
        return iter(self.examples)

    @property
    def labels(self) -> tuple[Intent, ...]:
        return tuple(sorted({example.intent for example in self.examples}))

    @property
    def distribution(self) -> dict[str, int]:
        counts = Counter(example.intent.value for example in self.examples)
        return {intent.value: counts[intent.value] for intent in self.labels}

    @property
    def fingerprint(self) -> str:
        """Order-independent SHA-256 over text/label pairs."""

        payload = [
            {"text": example.text, "intent": example.intent.value}
            for example in sorted(
                self.examples,
                key=lambda item: (
                    item.intent.value,
                    item.text.casefold(),
                    item.text,
                ),
            )
        ]
        canonical = json.dumps(
            payload,
            ensure_ascii=False,
            sort_keys=True,
            separators=(",", ":"),
        )
        return hashlib.sha256(canonical.encode("utf-8")).hexdigest()

    def subset(self, examples: tuple[IntentExample, ...]) -> "IntentDataset":
        return IntentDataset(examples=tuple(examples), source=self.source)


def dataset_path(config: AppConfig) -> Path:
    return config.paths.data_dir / config.training.dataset_file


def probe_dataset_path(config: AppConfig) -> Path:
    return config.paths.data_dir / config.training.probe_file


def load_intent_dataset(
    path: str | Path,
    *,
    require_all_labels: bool = False,
) -> IntentDataset:
    """Load JSONL rows of ``{"text": ..., "intent": ...}``.

    Duplicate query text is rejected: it would silently weight one phrasing and
    could hide contradictory labels. Labels must be one of the declared
    :class:`Intent` values.
    """

    file_path = Path(path)
    if not file_path.is_file():
        raise TrainingDataError(
            f"Intent dataset not found: {file_path}",
            details={"path": str(file_path)},
        )

    examples: list[IntentExample] = []
    seen: dict[str, str] = {}
    for line_number, raw_line in enumerate(
        file_path.read_text(encoding="utf-8").splitlines(), start=1
    ):
        line = raw_line.strip()
        if not line:
            continue
        try:
            row = json.loads(line)
        except json.JSONDecodeError as exc:
            raise TrainingDataError(
                f"Invalid JSON on line {line_number}",
                details={"line": line_number, "error": str(exc)},
            ) from exc
        if not isinstance(row, dict):
            raise TrainingDataError(
                f"Line {line_number} must be a JSON object",
                details={"line": line_number},
            )
        text = row.get("text")
        intent_value = row.get("intent")
        if not isinstance(text, str) or not text.strip():
            raise TrainingDataError(
                f"Line {line_number} requires a non-empty text field",
                details={"line": line_number},
            )
        if not isinstance(intent_value, str):
            raise TrainingDataError(
                f"Line {line_number} requires an intent field",
                details={"line": line_number},
            )
        try:
            intent = Intent(intent_value)
        except ValueError as exc:
            raise TrainingDataError(
                f"Unknown intent {intent_value!r} on line {line_number}",
                details={
                    "line": line_number,
                    "intent": intent_value,
                    "allowed": [value.value for value in TRAINING_LABELS],
                },
            ) from exc
        if intent not in TRAINING_LABELS:
            raise TrainingDataError(
                f"Rules-only intent {intent_value!r} cannot be used in a "
                f"semantic dataset on line {line_number}",
                details={
                    "line": line_number,
                    "intent": intent_value,
                    "allowed": [value.value for value in TRAINING_LABELS],
                },
            )

        key = text.strip().casefold()
        if key in seen:
            raise TrainingDataError(
                f"Duplicate query text on line {line_number}",
                details={
                    "line": line_number,
                    "previous_intent": seen[key],
                    "intent": intent.value,
                    "text": text.strip(),
                },
            )
        seen[key] = intent.value
        examples.append(IntentExample(text=text, intent=intent))

    if not examples:
        raise TrainingDataError(
            "Intent dataset contains no examples",
            details={"path": str(file_path)},
        )

    dataset = IntentDataset(examples=tuple(examples), source=str(file_path))
    _check_label_coverage(dataset, require_all_labels=require_all_labels)
    return dataset


def _check_label_coverage(
    dataset: IntentDataset,
    *,
    require_all_labels: bool,
) -> None:
    counts = Counter(example.intent for example in dataset)
    if require_all_labels:
        missing = [
            intent.value for intent in TRAINING_LABELS if intent not in counts
        ]
        if missing:
            raise TrainingDataError(
                "Dataset is missing required intent labels",
                details={"missing": missing},
            )
    thin = {
        intent.value: count
        for intent, count in counts.items()
        if count < 2
    }
    if thin:
        raise TrainingDataError(
            "Every intent needs at least two examples for a stratified split",
            details={"counts": thin},
        )


def stratified_split(
    dataset: IntentDataset,
    *,
    test_size: float,
    seed: int,
) -> tuple[tuple[IntentExample, ...], tuple[IntentExample, ...]]:
    """Deterministic, label-preserving train/test split."""

    from sklearn.model_selection import train_test_split

    if not 0.0 < test_size < 0.5:
        raise TrainingDataError(
            "test_size must be between 0 and 0.5",
            details={"test_size": test_size},
        )

    texts = [example.text for example in dataset]
    labels = [example.intent.value for example in dataset]
    train_texts, test_texts, train_labels, test_labels = train_test_split(
        texts,
        labels,
        test_size=test_size,
        random_state=seed,
        stratify=labels,
        shuffle=True,
    )

    train = tuple(
        IntentExample(text=text, intent=Intent(label))
        for text, label in zip(train_texts, train_labels)
    )
    test = tuple(
        IntentExample(text=text, intent=Intent(label))
        for text, label in zip(test_texts, test_labels)
    )

    if not train or not test:
        raise TrainingDataError("train/test split produced an empty side")
    if {example.intent for example in train} != {
        example.intent for example in test
    }:
        raise TrainingDataError(
            "Stratified split lost an intent label; add examples per label"
        )
    return train, test
