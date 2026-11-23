"""Unit tests for temperature calibration and reliability metrics (Step 5)."""

from __future__ import annotations

import math

import pytest

import excel_assistant.confidence.calibration as calibration
from excel_assistant.confidence.calibration import (
    band_probe_stats,
    build_calibration_profile,
    fit_temperature,
    multiclass_brier,
    reliability_metrics,
    temperature_probabilities,
)
from excel_assistant.schemas.nlu import Intent
from excel_assistant.schemas.training import ModelKind
from excel_assistant.training.dataset import IntentExample

pytestmark = pytest.mark.unit


def _distribution(**scores: float) -> dict[Intent, float]:
    return {Intent(name): score for name, score in scores.items()}


def test_temperature_one_is_identity() -> None:
    raw = _distribution(aggregate=0.7, filter_rows=0.2, sort_rows=0.1)
    scaled = temperature_probabilities(raw, 1.0)
    for intent, probability in raw.items():
        assert scaled[intent] == pytest.approx(probability)
    assert sum(scaled.values()) == pytest.approx(1.0)


def test_temperature_below_one_sharpens_distribution() -> None:
    raw = _distribution(aggregate=0.6, filter_rows=0.3, sort_rows=0.1)
    scaled = temperature_probabilities(raw, 0.3)
    assert scaled[Intent.AGGREGATE] > raw[Intent.AGGREGATE]
    assert sum(scaled.values()) == pytest.approx(1.0)


def test_temperature_above_one_softens_distribution() -> None:
    raw = _distribution(aggregate=0.9, filter_rows=0.08, sort_rows=0.02)
    scaled = temperature_probabilities(raw, 3.0)
    assert scaled[Intent.AGGREGATE] < raw[Intent.AGGREGATE]
    assert sum(scaled.values()) == pytest.approx(1.0)


def test_temperature_rejects_invalid_values() -> None:
    with pytest.raises(ValueError):
        temperature_probabilities(_distribution(aggregate=1.0), 0.0)
    with pytest.raises(ValueError):
        temperature_probabilities(_distribution(aggregate=1.0), -1.0)


def test_temperature_handles_empty_distribution() -> None:
    assert temperature_probabilities({}, 0.5) == {}


def test_fit_temperature_recovers_known_sharpening() -> None:
    base = _distribution(aggregate=0.6, filter_rows=0.3, sort_rows=0.1)
    fitted = fit_temperature([(base, Intent.AGGREGATE)] * 20)
    # All truths sit on the argmax, so NLL favours a sharper distribution.
    assert 0.0 < fitted < 1.0
    sharpened = temperature_probabilities(base, fitted)
    assert sharpened[Intent.AGGREGATE] > base[Intent.AGGREGATE]

    mixed = [(base, Intent.AGGREGATE), (base, Intent.FILTER_ROWS)] * 20
    assert fit_temperature(mixed) > fitted  # mixed truths favour softening


def test_fit_temperature_requires_samples() -> None:
    with pytest.raises(ValueError):
        fit_temperature([])


def test_reliability_metrics_asymmetric_bins() -> None:
    """The last equal-width bin must include the 1.0 boundary."""

    metrics = reliability_metrics(
        slice_name="probe",
        confidences=[0.95, 1.0, 0.65, 0.70],
        predictions=[Intent.AGGREGATE, Intent.AGGREGATE, Intent.SORT_ROWS, Intent.FILTER_ROWS],
        truths=[Intent.AGGREGATE, Intent.FILTER_ROWS, Intent.SORT_ROWS, Intent.FILTER_ROWS],
    )
    high = next(bin for bin in metrics.bins if bin.lower == 0.9 and bin.upper == 1.0)
    assert high.count == 2
    assert high.accuracy == 0.5
    assert metrics.example_count == 4
    assert 0.0 <= metrics.ece <= 1.0
    assert metrics.mce >= metrics.ece


def test_reliability_metrics_validates_alignment() -> None:
    with pytest.raises(ValueError):
        reliability_metrics(
            slice_name="probe",
            confidences=[0.9],
            predictions=[Intent.AGGREGATE, Intent.FILTER_ROWS],
            truths=[Intent.AGGREGATE],
        )


def test_band_probe_stats() -> None:
    coverage, accuracy = band_probe_stats(
        confidences=[0.95, 0.92, 0.50],
        predictions=[Intent.AGGREGATE, Intent.SORT_ROWS, Intent.AGGREGATE],
        truths=[Intent.AGGREGATE, Intent.AGGREGATE, Intent.AGGREGATE],
        threshold=0.90,
    )
    assert coverage == pytest.approx(2 / 3)
    assert accuracy == pytest.approx(0.5)


def test_band_probe_stats_empty_high_band() -> None:
    assert band_probe_stats([0.2], [Intent.AGGREGATE], [Intent.AGGREGATE], 0.9) == (
        0.0,
        0.0,
    )


def test_multiclass_brier_perfect_and_worst() -> None:
    perfect = _distribution(aggregate=1.0, filter_rows=0.0)
    assert multiclass_brier(
        [perfect, perfect], [Intent.AGGREGATE, Intent.AGGREGATE]
    ) == pytest.approx(0.0)
    # For a two-class distribution, predicting the opposite label scores 2.0.
    inverted = _distribution(aggregate=0.0, filter_rows=1.0)
    assert multiclass_brier(
        [inverted, inverted], [Intent.AGGREGATE, Intent.AGGREGATE]
    ) == pytest.approx(2.0)


class _FakeModel:
    """Step 4 protocol double with deliberately over-confident probabilities."""

    def probabilities(self, texts: list[str]) -> list[dict[Intent, float]]:
        output: list[dict[Intent, float]] = []
        for text in texts:
            if "filter" in text:
                output.append(
                    _distribution(filter_rows=0.85, aggregate=0.10, sort_rows=0.05)
                )
            else:
                output.append(
                    _distribution(aggregate=0.85, filter_rows=0.10, sort_rows=0.05)
                )
        return output


def test_build_calibration_profile_records_raw_and_calibrated_evidence(
    config, tmp_path
) -> None:
    model_file = tmp_path / "intent_tfidf.joblib"
    model_file.write_bytes(b"fake artefact")
    holdout = [
        IntentExample(text=f"sum sales {index}", intent=Intent.AGGREGATE)
        for index in range(6)
    ]
    holdout += [
        IntentExample(text=f"filter rows {index}", intent=Intent.FILTER_ROWS)
        for index in range(4)
    ]
    probe = [
        IntentExample(text=f"probe aggregate {index}", intent=Intent.AGGREGATE)
        for index in range(3)
    ]
    probe += [
        IntentExample(text=f"probe filter {index}", intent=Intent.FILTER_ROWS)
        for index in range(2)
    ]

    profile = build_calibration_profile(
        config=config,
        model=_FakeModel(),
        model_kind=ModelKind.TFIDF_LOGISTIC_REGRESSION,
        holdout_examples=holdout,
        probe_examples=probe,
        dataset_hash="a" * 64,
        model_file=model_file,
    )

    assert profile.temperature < 1.0  # over-confident scores are sharpened
    assert profile.raw_holdout.example_count == 10
    assert profile.raw_probe.example_count == 5
    assert profile.raw_holdout.brier > 0.0
    assert profile.calibrated_holdout.brier < profile.raw_holdout.brier
    assert profile.raw_probe.ece > profile.calibrated_probe.ece
    assert 0.0 <= profile.high_band_probe_accuracy <= 1.0
    assert 0.0 <= profile.high_band_probe_coverage <= 1.0
    assert profile.model_sha256 == "a" * 64 or len(profile.model_sha256) == 64


def test_temperature_fit_uses_only_the_deterministic_holdout_split(
    config, tmp_path, monkeypatch
) -> None:
    """Probe evidence records policy quality but must never fit temperature."""

    model_file = tmp_path / "intent_tfidf.joblib"
    model_file.write_bytes(b"fake artefact")
    holdout = (
        IntentExample(text="sum sales 1", intent=Intent.AGGREGATE),
        IntentExample(text="filter rows 1", intent=Intent.FILTER_ROWS),
        IntentExample(text="sort rows 1", intent=Intent.SORT_ROWS),
    )
    probe = (
        IntentExample(text="probe paraphrase total 1", intent=Intent.AGGREGATE),
        IntentExample(text="probe paraphrase filter 1", intent=Intent.FILTER_ROWS),
    )

    class _ProbeSensitiveModel:
        def probabilities(self, texts: list[str]) -> list[dict[Intent, float]]:
            distributions: list[dict[Intent, float]] = []
            for text in texts:
                if text.startswith("probe"):
                    distributions.append(
                        _distribution(aggregate=0.10, filter_rows=0.80, sort_rows=0.10)
                    )
                else:
                    distributions.append(
                        _distribution(aggregate=0.80, filter_rows=0.10, sort_rows=0.10)
                    )
            return distributions

    seen: dict[str, object] = {}
    original_fit = fit_temperature

    def _spy(samples):  # type: ignore[no-untyped-def]
        seen["count"] = len(samples)
        seen["truths"] = tuple(truth for _, truth in samples)
        return original_fit(samples)

    monkeypatch.setattr(calibration, "fit_temperature", _spy)

    profile = build_calibration_profile(
        config=config,
        model=_ProbeSensitiveModel(),
        model_kind=ModelKind.TFIDF_LOGISTIC_REGRESSION,
        holdout_examples=holdout,
        probe_examples=probe,
        dataset_hash="a" * 64,
        model_file=model_file,
    )

    assert seen["count"] == len(holdout)
    assert seen["truths"] == tuple(
        example.intent for example in holdout
    )
    assert profile.raw_probe.example_count == len(probe)


def test_temperature_scaling_preserves_ranking() -> None:
    raw = _distribution(aggregate=0.4, filter_rows=0.35, sort_rows=0.25)
    for temperature in (0.1, 0.5, 2.0, 10.0):
        scaled = temperature_probabilities(raw, temperature)
        ranked_raw = sorted(raw, key=lambda key: (-raw[key], key.value))
        ranked_scaled = sorted(scaled, key=lambda key: (-scaled[key], key.value))
        assert ranked_raw == ranked_scaled
        assert not math.isnan(sum(scaled.values()))
