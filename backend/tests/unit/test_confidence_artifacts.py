"""Unit tests for calibration persistence and the local-only loader."""

from __future__ import annotations

import shutil
from pathlib import Path

import pytest

from excel_assistant.config import AppConfig, load_config
from excel_assistant.confidence.artifacts import (
    calibration_path,
    load_calibration_bundle,
    verify_profile,
    write_calibration_bundle,
)
from excel_assistant.confidence.loader import SemanticFallback, _configured_kind
from excel_assistant.errors import ModelArtifactError, ModelUnavailableError
from excel_assistant.schemas.confidence import (
    CalibrationBundle,
    CalibrationMethod,
    CalibrationProfile,
    ReliabilityBin,
    ReliabilityMetrics,
)
from excel_assistant.schemas.nlu import Intent
from excel_assistant.schemas.training import ModelKind
from excel_assistant.training.artifacts import config_hash
from excel_assistant.training.dataset import dataset_path, load_intent_dataset

pytestmark = pytest.mark.unit

_HASH = "a" * 64


def _reliability(slice_name: str) -> ReliabilityMetrics:
    return ReliabilityMetrics(
        slice_name=slice_name,
        example_count=10,
        accuracy=0.9,
        mean_confidence=0.8,
        ece=0.1,
        mce=0.2,
        brier=0.05,
        bins=(
            ReliabilityBin(
                lower=0.8, upper=0.9, count=10, mean_confidence=0.8, accuracy=0.9
            ),
        ),
    )


def _profile(config: AppConfig, model_file: str, *, kind=None) -> CalibrationProfile:
    from pathlib import Path

    from excel_assistant.confidence.calibration import file_sha256

    model_kind = kind or ModelKind.TFIDF_LOGISTIC_REGRESSION
    path = Path(model_file)
    file_hash = file_sha256(path) if path.is_file() else _HASH
    return CalibrationProfile(
        model_kind=model_kind,
        method=CalibrationMethod.TEMPERATURE,
        temperature=0.44,
        model_file=model_file,
        model_sha256=file_hash,
        dataset_hash=load_intent_dataset(dataset_path(load_config())).fingerprint,
        config_hash=config_hash(config, model_kind),
        seed=42,
        fitted_at="2026-01-01T00:00:00+00:00",
        raw_holdout=_reliability("holdout"),
        raw_probe=_reliability("probe"),
        calibrated_holdout=_reliability("holdout"),
        calibrated_probe=_reliability("probe"),
        high_band_probe_accuracy=1.0,
        high_band_probe_coverage=0.5,
    )


def _bundle(config: AppConfig, model_file: str) -> CalibrationBundle:
    return CalibrationBundle(
        profiles={ModelKind.TFIDF_LOGISTIC_REGRESSION: _profile(config, model_file)}
    )


def _config_with_dataset(config: AppConfig, tmp_path: Path) -> AppConfig:
    data_dir = tmp_path / "data"
    data_dir.mkdir(exist_ok=True)
    shutil.copyfile(dataset_path(load_config()), dataset_path(config))
    return config


class _FakeModel:
    def probabilities(self, texts: list[str]) -> list[dict[Intent, float]]:
        return [
            {
                Intent.AGGREGATE: 0.60,
                Intent.FILTER_ROWS: 0.25,
                Intent.SCHEMA_QUERY: 0.15,
            }
            for _ in texts
        ]


def test_calibration_path_uses_models_directory(config) -> None:
    path = calibration_path(config)
    assert path.parent == config.paths.models_dir
    assert path.name == "intent_calibration.json"


def test_load_bundle_missing_file_raises_typed_error(config, tmp_path) -> None:
    config = config.model_copy(
        update={"paths": config.paths.model_copy(update={"backend_root": tmp_path})}
    )
    with pytest.raises(ModelUnavailableError) as exc:
        load_calibration_bundle(config)
    assert "calibrate-confidence" in exc.value.message


def test_load_bundle_invalid_json_raises_artifact_error(config, tmp_path) -> None:
    config = config.model_copy(
        update={"paths": config.paths.model_copy(update={"backend_root": tmp_path})}
    )
    (tmp_path / "models").mkdir()
    (tmp_path / "models" / "intent_calibration.json").write_text(
        "{bad json", encoding="utf-8"
    )
    with pytest.raises(ModelArtifactError):
        load_calibration_bundle(config)


def test_bundle_round_trip(config, tmp_path) -> None:
    config = config.model_copy(
        update={"paths": config.paths.model_copy(update={"backend_root": tmp_path})}
    )
    written = write_calibration_bundle(config, _bundle(config, "models/model.joblib"))
    assert written.is_file()
    assert load_calibration_bundle(config) == _bundle(config, "models/model.joblib")


def test_verify_profile_detects_config_drift(config, tmp_path) -> None:
    profile = _profile(config, str(tmp_path / "model.joblib")).model_copy(
        update={"config_hash": "b" * 64}
    )
    with pytest.raises(ModelArtifactError) as exc:
        verify_profile(config, profile)
    assert "different configuration" in exc.value.message


def test_verify_profile_detects_dataset_drift(config, tmp_path) -> None:
    profile = _profile(config, str(tmp_path / "model.joblib")).model_copy(
        update={"dataset_hash": "e" * 64}
    )
    with pytest.raises(ModelArtifactError) as exc:
        verify_profile(config, profile)
    assert "different dataset" in exc.value.message


def test_verify_profile_detects_missing_model(config, tmp_path) -> None:
    profile = _profile(config, str(tmp_path / "missing.joblib"))
    with pytest.raises(ModelUnavailableError):
        verify_profile(config, profile)


def test_verify_profile_detects_model_artefact_drift(config, tmp_path) -> None:
    model_file = tmp_path / "model.joblib"
    model_file.write_bytes(b"calibrated bytes")
    profile = _profile(config, str(model_file)).model_copy(
        update={"model_sha256": "d" * 64}
    )
    with pytest.raises(ModelArtifactError) as exc:
        verify_profile(config, profile)
    assert "different model artefact" in exc.value.message


def test_configured_kind_follows_policy(config) -> None:
    assert _configured_kind(config).value == "embedding_logistic_regression"
    tfidf = config.model_copy(
        update={
            "orchestration": config.orchestration.model_copy(
                update={"semantic_model": "tfidf"}
            )
        }
    )
    assert _configured_kind(tfidf).value == "tfidf_logistic_regression"


def test_semantic_fallback_uses_calibrated_probabilities(config, tmp_path) -> None:
    model_file = tmp_path / "model.joblib"
    model_file.write_bytes(b"fake")
    config = _config_with_dataset(
        config.model_copy(
            update={"paths": config.paths.model_copy(update={"backend_root": tmp_path})}
        ),
        tmp_path,
    )
    fallback = SemanticFallback(
        config,
        model_kind=ModelKind.TFIDF_LOGISTIC_REGRESSION,
        bundle=_bundle(config, str(model_file)),
        model=_FakeModel(),
    )

    assert fallback.available() is True
    prediction = fallback.predict("please total the amounts")

    assert prediction.intent is Intent.AGGREGATE
    assert prediction.raw_probability == pytest.approx(0.60)
    assert prediction.calibrated_confidence > 0.60  # T < 1 sharpens
    assert prediction.temperature == pytest.approx(0.44)
    assert prediction.top_two_gap > 0.0
    assert prediction.runner_up is not None
    assert prediction.advisory is True
    assert fallback.profile.method is CalibrationMethod.TEMPERATURE


def test_semantic_fallback_reports_unavailable_without_artifacts(config, tmp_path) -> None:
    config = config.model_copy(
        update={"paths": config.paths.model_copy(update={"backend_root": tmp_path})}
    )
    fallback = SemanticFallback(config)
    assert fallback.available() is False
    with pytest.raises(ModelUnavailableError):
        fallback.predict("paraphrase")


def test_semantic_fallback_rejects_wrong_calibration_profile(config, tmp_path) -> None:
    model_file = tmp_path / "model.joblib"
    model_file.write_bytes(b"fake")
    config = config.model_copy(
        update={"paths": config.paths.model_copy(update={"backend_root": tmp_path})}
    )
    drifted = _profile(config, str(model_file)).model_copy(
        update={"config_hash": "c" * 64}
    )
    fallback = SemanticFallback(
        config,
        model_kind=ModelKind.TFIDF_LOGISTIC_REGRESSION,
        bundle=CalibrationBundle(
            profiles={ModelKind.TFIDF_LOGISTIC_REGRESSION: drifted}
        ),
        model=_FakeModel(),
    )
    with pytest.raises(ModelArtifactError):
        fallback.predict("paraphrase")
