"""Confidence calibration for the advisory semantic fallback (Step 5).

Raw logistic-regression probabilities are *not* treated as confidence. This
module fits a single temperature parameter on the held-out split, then measures
the mapping on both the held-out split and the disjoint handcrafted probe set.
Only the fitted temperature is used at query time; the metrics are recorded in
a versioned artefact so the policy can be audited.

The maths uses only the standard library. Importing this module does not import
scikit-learn, joblib, numpy or a sentence transformer.
"""

from __future__ import annotations

import hashlib
import math
from collections.abc import Mapping, Sequence
from pathlib import Path
from typing import Any

from excel_assistant.config import AppConfig
from excel_assistant.schemas.confidence import (
    CalibrationMethod,
    CalibrationProfile,
    ReliabilityBin,
    ReliabilityMetrics,
)
from excel_assistant.schemas.nlu import Intent
from excel_assistant.schemas.training import ModelKind

_EPS = 1e-12
_TEMPERATURE_GRID = tuple(10 ** (value / 100.0) for value in range(-70, 101, 2))
_BIN_EDGES = tuple(index / 10.0 for index in range(11))


def temperature_probabilities(
    probabilities: Mapping[Intent, float],
    temperature: float,
) -> dict[Intent, float]:
    """Sharpen or soften a probability distribution with one parameter."""

    if temperature <= 0.0:
        raise ValueError("temperature must be greater than zero")
    logits = {
        intent: math.log(max(float(probability), _EPS)) / temperature
        for intent, probability in probabilities.items()
    }
    if not logits:
        return {}
    peak = max(logits.values())
    exponentials = {
        intent: math.exp(value - peak) for intent, value in logits.items()
    }
    total = sum(exponentials.values())
    return {intent: value / total for intent, value in exponentials.items()}


def _negative_log_likelihood(
    samples: Sequence[tuple[Mapping[Intent, float], Intent]],
    temperature: float,
) -> float:
    total = 0.0
    for probabilities, truth in samples:
        scaled = temperature_probabilities(probabilities, temperature)
        total += -math.log(max(scaled.get(truth, 0.0), _EPS))
    return total / len(samples)


def fit_temperature(
    samples: Sequence[tuple[Mapping[Intent, float], Intent]],
) -> float:
    """Fit one temperature by grid search over negative log-likelihood."""

    if not samples:
        raise ValueError("cannot fit calibration without samples")
    return min(
        (
            (_negative_log_likelihood(samples, temperature), temperature)
            for temperature in _TEMPERATURE_GRID
        ),
        key=lambda item: (item[0], item[1]),
    )[1]


def reliability_metrics(
    *,
    slice_name: str,
    confidences: Sequence[float],
    predictions: Sequence[Intent],
    truths: Sequence[Intent],
    brier: float = 0.0,
) -> ReliabilityMetrics:
    """Compute accuracy, ECE, MCE, Brier score and a reliability diagram."""

    if not (len(confidences) == len(predictions) == len(truths)):
        raise ValueError("confidences, predictions and truths must align")
    if not confidences:
        raise ValueError("reliability metrics require at least one example")
    count = len(confidences)
    bins: list[ReliabilityBin] = []
    ece = 0.0
    mce = 0.0
    for index in range(len(_BIN_EDGES) - 1):
        lower = _BIN_EDGES[index]
        upper = _BIN_EDGES[index + 1]
        is_last = index == len(_BIN_EDGES) - 2
        members = [
            position
            for position, confidence in enumerate(confidences)
            if (lower <= confidence < upper)
            or (is_last and lower <= confidence <= upper)
        ]
        if not members:
            continue
        bin_count = len(members)
        mean_confidence = sum(confidences[position] for position in members) / bin_count
        accuracy = sum(
            1.0 for position in members if predictions[position] is truths[position]
        ) / bin_count
        gap = abs(accuracy - mean_confidence)
        ece += (bin_count / count) * gap
        mce = max(mce, gap)
        bins.append(
            ReliabilityBin(
                lower=lower,
                upper=upper,
                count=bin_count,
                mean_confidence=mean_confidence,
                accuracy=accuracy,
            )
        )
    accuracy = sum(
        1.0 for prediction, truth in zip(predictions, truths) if prediction is truth
    ) / count
    mean_confidence = sum(confidences) / count
    return ReliabilityMetrics(
        slice_name=slice_name,
        example_count=count,
        accuracy=accuracy,
        mean_confidence=mean_confidence,
        ece=ece,
        mce=mce,
        brier=brier,
        bins=tuple(bins),
    )


def multiclass_brier(
    distributions: Sequence[Mapping[Intent, float]],
    truths: Sequence[Intent],
) -> float:
    """Multiclass Brier score used by the calibration artefact."""

    if len(distributions) != len(truths):
        raise ValueError("distributions and truths must align")
    labels = sorted(distributions[0], key=lambda intent: intent.value)
    total = 0.0
    for distribution, truth in zip(distributions, truths):
        for label in labels:
            target = 1.0 if label is truth else 0.0
            total += (float(distribution.get(label, 0.0)) - target) ** 2
    return total / len(truths)


def file_sha256(path: Path) -> str:
    """SHA-256 of a file's raw bytes, used for artefact drift checks."""

    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _prediction_set(
    model: Any,
    examples: Sequence[Any],
) -> tuple[
    tuple[dict[Intent, float], ...],
    tuple[Intent, ...],
    tuple[Intent, ...],
    tuple[float, ...],
]:
    distributions = tuple(model.probabilities([example.text for example in examples]))
    truths = tuple(example.intent for example in examples)
    predictions = tuple(max(distribution, key=distribution.get) for distribution in distributions)
    confidences = tuple(
        max(distribution.values()) for distribution in distributions
    )
    return distributions, predictions, truths, confidences


def _scaled_distributions(
    distributions: Sequence[Mapping[Intent, float]],
    temperature: float,
) -> tuple[dict[Intent, float], ...]:
    return tuple(
        temperature_probabilities(distribution, temperature)
        for distribution in distributions
    )


def band_probe_stats(
    confidences: Sequence[float],
    predictions: Sequence[Intent],
    truths: Sequence[Intent],
    threshold: float,
) -> tuple[float, float]:
    """Coverage and accuracy of the high-confidence band on the probe set."""

    members = [
        index for index, confidence in enumerate(confidences) if confidence >= threshold
    ]
    if not members:
        return 0.0, 0.0
    accuracy = sum(
        1.0 for index in members if predictions[index] is truths[index]
    ) / len(members)
    return len(members) / len(truths), accuracy


def build_calibration_profile(
    *,
    config: AppConfig,
    model: Any,
    model_kind: ModelKind,
    holdout_examples: Sequence[Any],
    probe_examples: Sequence[Any],
    dataset_hash: str,
    model_file: Path,
) -> CalibrationProfile:
    """Fit and evaluate one calibration profile.

    ``model`` follows the Step 4 ``IntentProbabilityModel`` protocol. Step 4
    helpers are imported lazily so importing this module stays lightweight.
    """

    from excel_assistant.training.artifacts import config_hash, utc_now_iso

    if not holdout_examples or not probe_examples:
        raise ValueError("calibration needs non-empty hold-out and probe slices")

    raw_holdout, holdout_predictions, holdout_truths, raw_holdout_conf = (
        _prediction_set(model, holdout_examples)
    )
    raw_probe, probe_predictions, probe_truths, raw_probe_conf = _prediction_set(
        model, probe_examples
    )
    temperature = fit_temperature(
        tuple(zip(raw_holdout, holdout_truths))
    )
    calibrated_holdout = _scaled_distributions(raw_holdout, temperature)
    calibrated_probe = _scaled_distributions(raw_probe, temperature)
    calibrated_holdout_conf = tuple(
        max(distribution.values()) for distribution in calibrated_holdout
    )
    calibrated_probe_conf = tuple(
        max(distribution.values()) for distribution in calibrated_probe
    )

    raw_holdout_metrics = reliability_metrics(
        slice_name="holdout",
        confidences=raw_holdout_conf,
        predictions=holdout_predictions,
        truths=holdout_truths,
        brier=multiclass_brier(raw_holdout, holdout_truths),
    )
    raw_probe_metrics = reliability_metrics(
        slice_name="probe",
        confidences=raw_probe_conf,
        predictions=probe_predictions,
        truths=probe_truths,
        brier=multiclass_brier(raw_probe, probe_truths),
    )
    calibrated_holdout_metrics = reliability_metrics(
        slice_name="holdout",
        confidences=calibrated_holdout_conf,
        predictions=holdout_predictions,
        truths=holdout_truths,
        brier=multiclass_brier(calibrated_holdout, holdout_truths),
    )
    calibrated_probe_metrics = reliability_metrics(
        slice_name="probe",
        confidences=calibrated_probe_conf,
        predictions=probe_predictions,
        truths=probe_truths,
        brier=multiclass_brier(calibrated_probe, probe_truths),
    )

    coverage, high_accuracy = band_probe_stats(
        calibrated_probe_conf,
        probe_predictions,
        probe_truths,
        config.orchestration.high_threshold,
    )
    return CalibrationProfile(
        model_kind=model_kind,
        method=CalibrationMethod.TEMPERATURE,
        temperature=temperature,
        model_file=str(model_file),
        model_sha256=file_sha256(model_file),
        dataset_hash=dataset_hash,
        config_hash=config_hash(config, model_kind),
        seed=config.training.seed,
        fitted_at=utc_now_iso(),
        raw_holdout=raw_holdout_metrics,
        raw_probe=raw_probe_metrics,
        calibrated_holdout=calibrated_holdout_metrics,
        calibrated_probe=calibrated_probe_metrics,
        high_band_probe_accuracy=high_accuracy,
        high_band_probe_coverage=coverage,
        notes=(
            "temperature fitted on held-out split by grid-search NLL",
            f"grid size: {len(_TEMPERATURE_GRID)}",
        ),
    )


__all__ = [
    "band_probe_stats",
    "build_calibration_profile",
    "file_sha256",
    "fit_temperature",
    "multiclass_brier",
    "reliability_metrics",
    "temperature_probabilities",
]
