"""Integration checks for Step 5 calibration artefact reproducibility."""

from __future__ import annotations

import shutil
from pathlib import Path

import pytest

from excel_assistant.config import AppConfig, load_config
from excel_assistant.confidence.artifacts import (
    load_calibration_bundle,
    verify_profile,
    write_calibration_bundle,
)
from excel_assistant.confidence.calibration import (
    build_calibration_profile,
    file_sha256,
)
from excel_assistant.schemas.confidence import CalibrationBundle, CalibrationProfile
from excel_assistant.schemas.nlu import Intent
from excel_assistant.schemas.training import ModelKind
from excel_assistant.training.artifacts import config_hash
from excel_assistant.training.dataset import (
    dataset_path,
    load_intent_dataset,
    probe_dataset_path,
)

pytestmark = pytest.mark.integration

_FIXED = {
    Intent.AGGREGATE: 0.60,
    Intent.FILTER_ROWS: 0.25,
    Intent.SORT_ROWS: 0.10,
    Intent.SCHEMA_QUERY: 0.05,
}


class _DeterministicModel:
    def probabilities(self, texts: list[str]) -> list[dict[Intent, float]]:
        return [dict(_FIXED) for _ in texts]


def _temporary_backend(tmp_path: Path, source: AppConfig) -> AppConfig:
    data_dir = tmp_path / "data"
    data_dir.mkdir()
    models_dir = tmp_path / "models"
    models_dir.mkdir()
    shutil.copyfile(dataset_path(source), dataset_path(load_config(backend_root=tmp_path)))
    shutil.copyfile(
        probe_dataset_path(source), probe_dataset_path(load_config(backend_root=tmp_path))
    )
    (models_dir / "intent_tfidf.joblib").write_bytes(b"reproducible model bytes")
    return load_config(backend_root=tmp_path)


def test_calibration_bundle_is_reproducible_and_hash_verified(
    tmp_path: Path, config: AppConfig
) -> None:
    local = _temporary_backend(tmp_path, config)
    dataset = load_intent_dataset(
        dataset_path(local), require_all_labels=True
    )
    probe = load_intent_dataset(probe_dataset_path(local), require_all_labels=True)
    model_file = local.paths.models_dir / "intent_tfidf.joblib"
    kind = ModelKind.TFIDF_LOGISTIC_REGRESSION
    holdout = tuple(dataset.examples[:20])

    def build() -> CalibrationProfile:
        return build_calibration_profile(
            config=local,
            model=_DeterministicModel(),
            model_kind=kind,
            holdout_examples=holdout,
            probe_examples=tuple(probe.examples[:10]),
            dataset_hash=dataset.fingerprint,
            model_file=model_file,
        )

    first = build()
    second = build()
    first_payload = first.model_dump(mode="json")
    second_payload = second.model_dump(mode="json")
    first_payload.pop("fitted_at")
    second_payload.pop("fitted_at")
    assert first_payload == second_payload

    bundle = CalibrationBundle(bundle_version=1, profiles={kind: first})
    written = write_calibration_bundle(local, bundle)
    assert written.is_file()
    assert load_calibration_bundle(local) == bundle

    loaded_profile = load_calibration_bundle(local).profiles[kind]
    assert loaded_profile.dataset_hash == dataset.fingerprint
    assert loaded_profile.config_hash == config_hash(local, kind)
    assert loaded_profile.model_sha256 == file_sha256(model_file)
    verify_profile(local, loaded_profile)
