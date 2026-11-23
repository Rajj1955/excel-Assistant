"""Calibration artefact persistence and drift checks (Step 5)."""

from __future__ import annotations

import json
from pathlib import Path

from pydantic import ValidationError

from excel_assistant.config import AppConfig
from excel_assistant.confidence.calibration import file_sha256
from excel_assistant.errors import (
    ModelArtifactError,
    ModelUnavailableError,
    TrainingDataError,
)
from excel_assistant.schemas.confidence import CalibrationBundle, CalibrationProfile
from excel_assistant.training.artifacts import config_hash
from excel_assistant.training.dataset import dataset_path, load_intent_dataset


def calibration_path(config: AppConfig) -> Path:
    """Location of the versioned calibration bundle."""

    return config.paths.models_dir / config.orchestration.calibration_file


def load_calibration_bundle(config: AppConfig) -> CalibrationBundle:
    """Load the local calibration bundle without any network access."""

    path = calibration_path(config)
    if not path.is_file():
        raise ModelUnavailableError(
            "confidence-calibration",
            str(path),
            hint=(
                "Train the intent model, then run "
                "`python -m excel_assistant.cli calibrate-confidence`."
            ),
        )
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise ModelArtifactError(
            "Could not read the confidence calibration artefact",
            details={"path": str(path), "error": str(exc)},
        ) from exc
    try:
        return CalibrationBundle.model_validate(payload)
    except ValidationError as exc:
        raise ModelArtifactError(
            "Confidence calibration artefact is invalid",
            details={"path": str(path), "error": str(exc)},
        ) from exc


def write_calibration_bundle(config: AppConfig, bundle: CalibrationBundle) -> Path:
    """Atomically persist a calibration bundle."""

    path = calibration_path(config)
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(path.name + ".tmp")
    temporary.write_text(
        json.dumps(
            bundle.model_dump(mode="json"),
            indent=2,
            ensure_ascii=False,
            sort_keys=True,
        ),
        encoding="utf-8",
    )
    temporary.replace(path)
    return path


def verify_profile(config: AppConfig, profile: CalibrationProfile) -> None:
    """Reject a profile whose configuration or estimator no longer matches."""

    expected = config_hash(config, profile.model_kind)
    if profile.config_hash != expected:
        raise ModelArtifactError(
            "Calibration profile was fitted with a different configuration",
            details={
                "model_kind": profile.model_kind.value,
                "expected": expected,
                "actual": profile.config_hash,
            },
        )
    try:
        expected_dataset_hash = load_intent_dataset(dataset_path(config)).fingerprint
    except TrainingDataError as exc:
        raise ModelArtifactError(
            "Could not verify the calibration dataset fingerprint",
            details={"error": str(exc)},
        ) from exc
    if profile.dataset_hash != expected_dataset_hash:
        raise ModelArtifactError(
            "Calibration profile was fitted with a different dataset",
            details={
                "model_kind": profile.model_kind.value,
                "expected": expected_dataset_hash,
                "actual": profile.dataset_hash,
            },
        )

    model_file = Path(profile.model_file)
    if not model_file.is_file():
        raise ModelUnavailableError(
            "intent-model",
            str(model_file),
            hint="Train the model offline before using semantic fallback.",
        )
    actual_hash = file_sha256(model_file)
    if profile.model_sha256 != actual_hash:
        raise ModelArtifactError(
            "Calibration profile was fitted with a different model artefact",
            details={
                "model_kind": profile.model_kind.value,
                "expected": profile.model_sha256,
                "actual": actual_hash,
            },
        )


__all__ = [
    "calibration_path",
    "load_calibration_bundle",
    "verify_profile",
    "write_calibration_bundle",
]
