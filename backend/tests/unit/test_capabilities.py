"""Capability detection tests (no heavy imports, no network)."""

from __future__ import annotations

from pathlib import Path

import pytest

from excel_assistant.config import AppConfig
from excel_assistant.runtime.capabilities import (
    detect_capabilities,
    hf_cache_dir,
    module_available,
    sentence_transformer_cached,
)

pytestmark = pytest.mark.unit


def test_report_structure(config: AppConfig, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("HF_HUB_OFFLINE", "1")
    report = detect_capabilities(config)

    expected = {
        "python",
        "pandas",
        "numpy",
        "openpyxl",
        "scikit-learn",
        "pydantic",
        "joblib",
        "spacy",
        "spacy-model",
        "sentence-transformers",
        "sentence-transformer-model",
        "rapidfuzz",
        "streamlit",
    }
    assert {component.name for component in report.components} == expected
    assert report.offline is True
    assert report.phase == config.phase.current_phase

    payload = report.to_dict()
    assert set(payload) == {"phase", "offline", "components", "missing_required"}
    assert report.get("pandas") is not None
    assert report.get("pandas").available is True


def test_module_availability() -> None:
    assert module_available("json") is True
    assert module_available("definitely_not_a_real_module_xyz") is False


def test_sentence_transformer_cache_detection(tmp_path: Path) -> None:
    empty_folder = tmp_path / "models--sentence-transformers--all-MiniLM-L6-v2"
    empty_folder.mkdir()
    assert not sentence_transformer_cached(
        "sentence-transformers/all-MiniLM-L6-v2", tmp_path
    )

    snapshot = empty_folder / "snapshots" / "abc123"
    snapshot.mkdir(parents=True)
    assert not sentence_transformer_cached(
        "sentence-transformers/all-MiniLM-L6-v2", tmp_path
    )

    (snapshot / "config.json").write_text("{}", encoding="utf-8")
    assert sentence_transformer_cached(
        "sentence-transformers/all-MiniLM-L6-v2", tmp_path
    )
    assert not sentence_transformer_cached("other/model", tmp_path)


def test_hf_cache_dir_honours_env(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setenv("HF_HUB_CACHE", str(tmp_path))
    assert hf_cache_dir() == tmp_path
