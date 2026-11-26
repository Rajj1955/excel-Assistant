"""Offline import guards for the Step 4 training package."""

from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path

import pytest

pytestmark = pytest.mark.architecture

BACKEND_ROOT = Path(__file__).resolve().parents[2]
OFFLINE_VARS = {
    "HF_HUB_OFFLINE",
    "TRANSFORMERS_OFFLINE",
    "HF_HUB_DISABLE_TELEMETRY",
    "HF_HUB_DISABLE_IMPLICIT_TOKEN",
    "TOKENIZERS_PARALLELISM",
}


def _run(code: str) -> subprocess.CompletedProcess[str]:
    env = {key: value for key, value in os.environ.items() if key not in OFFLINE_VARS}
    env["PYTHONPATH"] = str(BACKEND_ROOT)
    env["PYTHONIOENCODING"] = "utf-8"
    return subprocess.run(
        [sys.executable, "-c", code],
        cwd=BACKEND_ROOT,
        env=env,
        capture_output=True,
        text=True,
        timeout=180,
        check=False,
    )


def test_training_import_is_offline_and_lightweight() -> None:
    code = """
import json
import os
import socket
import sys

class NetworkBlocked(RuntimeError):
    pass

def blocked(*args, **kwargs):
    raise NetworkBlocked("network access attempted")

socket.socket.connect = blocked
socket.socket.connect_ex = blocked
socket.create_connection = blocked
socket.getaddrinfo = blocked

import excel_assistant.training
from excel_assistant.nlu import interpret_query

result = interpret_query("not (department is IT and salary > 50000)").result
heavy = {
    name: name in sys.modules
    for name in (
        "spacy",
        "sentence_transformers",
        "torch",
        "sklearn",
        "pandas",
        "numpy",
        "joblib",
    )
}
print(json.dumps({
    "intent": result.intent.value,
    "negated": result.condition_group.negated,
    "heavy": heavy,
    "hf_offline": os.environ.get("HF_HUB_OFFLINE"),
    "transformers_offline": os.environ.get("TRANSFORMERS_OFFLINE"),
    "telemetry_off": os.environ.get("HF_HUB_DISABLE_TELEMETRY"),
}))
"""
    completed = _run(code)
    assert completed.returncode == 0, completed.stderr
    payload = json.loads(completed.stdout.strip().splitlines()[-1])

    assert payload["intent"] == "filter_rows"
    assert payload["negated"] is True
    assert payload["heavy"] == {
        "spacy": False,
        "sentence_transformers": False,
        "torch": False,
        "sklearn": False,
        "pandas": False,
        "numpy": False,
        "joblib": False,
    }
    assert payload["hf_offline"] == "1"
    assert payload["transformers_offline"] == "1"
    assert payload["telemetry_off"] == "1"


def test_training_evaluation_module_import_has_no_ml_side_effects() -> None:
    code = """
import json
import sys

import excel_assistant.training.evaluation
import excel_assistant.training.classifier
import excel_assistant.training.dataset
import excel_assistant.training.artifacts

print(json.dumps({
    name: name in sys.modules
    for name in ("sklearn", "joblib", "sentence_transformers", "torch")
}))
"""
    completed = _run(code)
    assert completed.returncode == 0, completed.stderr
    payload = json.loads(completed.stdout.strip().splitlines()[-1])
    assert payload == {
        "sklearn": False,
        "joblib": False,
        "sentence_transformers": False,
        "torch": False,
    }
