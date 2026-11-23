"""CLI tests for offline training and evaluation commands."""

from __future__ import annotations

import json

import pytest

from excel_assistant.cli import main
from excel_assistant.errors import ModelUnavailableError

pytestmark = pytest.mark.unit


def test_train_intent_emits_json_without_persisting(capsys) -> None:
    exit_code = main(
        ["train-intent", "--model", "tfidf", "--no-cv", "--no-persist"]
    )
    captured = capsys.readouterr()

    assert exit_code == 0
    payload = json.loads(captured.out)
    assert payload["model_kind"] == "tfidf_logistic_regression"
    assert payload["example_count"] == 450
    assert payload["train_examples"] == 360
    assert payload["test_examples"] == 90
    assert payload["cross_validation"] is None
    assert payload["probe"]["example_count"] == 72
    assert payload["model_file"] is None
    assert payload["report_file"] is None
    assert 0.0 <= payload["accuracy"] <= 1.0


def test_evaluate_intent_surfaces_a_typed_artifact_error(
    monkeypatch: pytest.MonkeyPatch,
    capsys,
) -> None:
    def missing(*args, **kwargs):
        raise ModelUnavailableError(
            "intent-model",
            "missing.joblib",
            hint="Train it offline first.",
        )

    monkeypatch.setattr(
        "excel_assistant.training.evaluation.evaluate_tfidf_artifact",
        missing,
    )

    exit_code = main(["evaluate-intent", "--model", "tfidf", "--no-persist"])
    captured = capsys.readouterr()

    assert exit_code == 2
    payload = json.loads(captured.out)
    assert payload["code"] == "model_unavailable"
    assert "missing.joblib" in payload["message"]


def test_unknown_model_backend_is_rejected_by_argparse(capsys) -> None:
    with pytest.raises(SystemExit) as info:
        main(["train-intent", "--model", "magic"])

    assert info.value.code == 2
    assert "invalid choice" in capsys.readouterr().err
