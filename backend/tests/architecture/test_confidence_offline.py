"""Architecture guards for Step 5 offline, deterministic confidence policy."""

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


def _run(
    code: str, *, extra_env: dict[str, str] | None = None
) -> subprocess.CompletedProcess[str]:
    env = {key: value for key, value in os.environ.items() if key not in OFFLINE_VARS}
    env["PYTHONPATH"] = str(BACKEND_ROOT)
    env["PYTHONIOENCODING"] = "utf-8"
    env.update(extra_env or {})
    return subprocess.run(
        [sys.executable, "-c", code],
        cwd=BACKEND_ROOT,
        env=env,
        capture_output=True,
        text=True,
        timeout=180,
        check=False,
    )


def test_confidence_import_is_offline_and_lightweight() -> None:
    code = """
import json
import os
import socket
import sys

def blocked(*args, **kwargs):
    raise RuntimeError("network access attempted")

socket.socket.connect = blocked
socket.socket.connect_ex = blocked
socket.create_connection = blocked
socket.getaddrgetbyname = blocked
socket.getaddrinfo = blocked

import excel_assistant.confidence
from excel_assistant.confidence import ConfidenceOrchestrator, orchestrate_query

decision = orchestrate_query("what columns are in the workbook")
heavy = {
    name: name in sys.modules
    for name in (
        "spacy", "sentence_transformers", "torch", "sklearn",
        "pandas", "numpy", "joblib", "transformers",
    )
}
print(json.dumps({
    "decision": decision.decision.value,
    "source": decision.source.value,
    "heavy": heavy,
    "hf_offline": os.environ.get("HF_HUB_OFFLINE"),
    "transformers_offline": os.environ.get("TRANSFORMERS_OFFLINE"),
    "telemetry_off": os.environ.get("HF_HUB_DISABLE_TELEMETRY"),
}))
"""
    completed = _run(code)
    assert completed.returncode == 0, completed.stderr
    payload = json.loads(completed.stdout.strip().splitlines()[-1])
    assert payload["decision"] == "proceed"
    assert payload["source"] == "rules"
    assert payload["heavy"] == {name: False for name in payload["heavy"]}
    assert payload["hf_offline"] == "1"
    assert payload["transformers_offline"] == "1"
    assert payload["telemetry_off"] == "1"


def test_confidence_modules_do_not_import_llm_clients() -> None:
    code = """
import json
import sys

import excel_assistant.confidence.artifacts
import excel_assistant.confidence.calibration
import excel_assistant.confidence.loader
import excel_assistant.confidence.orchestrator
import excel_assistant.confidence.responses

print(json.dumps({
    name: name in sys.modules
    for name in ("openai", "anthropic", "httpx", "requests", "google.generativeai")
}))
"""
    completed = _run(code)
    assert completed.returncode == 0, completed.stderr
    assert json.loads(completed.stdout.strip().splitlines()[-1]) == {
        "openai": False,
        "anthropic": False,
        "httpx": False,
        "requests": False,
        "google.generativeai": False,
    }


def test_confidence_layer_has_no_hidden_workbook_execution() -> None:
    code = """
import json
import sys

from excel_assistant.confidence import orchestrate_query, to_assistant_response

decision = orchestrate_query("what columns are in the workbook")
response = to_assistant_response(decision)
print(json.dumps({
    "decision": decision.decision.value,
    "status": response.status.value,
    "execution_modules": sorted(
        name for name in sys.modules if name.startswith("excel_assistant.execution")
    ),
    "workbook_writers": [
        name for name in ("openpyxl", "xlsxwriter")
        if name in sys.modules
    ],
}))
"""
    completed = _run(code)
    assert completed.returncode == 0, completed.stderr
    payload = json.loads(completed.stdout.strip().splitlines()[-1])
    assert payload["decision"] == "proceed"
    assert payload["status"] == "ok"
    assert payload["execution_modules"] == []
    assert payload["workbook_writers"] == []


def test_confidence_thresholds_follow_environment_overrides() -> None:
    code = """
import json
from excel_assistant.config import load_config
config = load_config()
print(json.dumps({
    "semantic_enabled": config.orchestration.semantic_enabled,
    "semantic_model": config.orchestration.semantic_model,
    "high": config.orchestration.high_threshold,
    "medium": config.orchestration.medium_threshold,
    "reject": config.orchestration.reject_threshold,
    "gap": config.orchestration.min_top_two_gap,
}))
"""
    completed = _run(
        code,
        extra_env={
            "EXCEL_ASSISTANT_SEMANTIC_ENABLED": "false",
            "EXCEL_ASSISTANT_CONFIDENCE_HIGH": "0.91",
            "EXCEL_ASSISTANT_CONFIDENCE_MEDIUM": "0.71",
            "EXCEL_ASSISTANT_CONFIDENCE_REJECT": "0.41",
            "EXCEL_ASSISTANT_CONFIDENCE_GAP": "0.31",
        },
    )
    assert completed.returncode == 0, completed.stderr
    payload = json.loads(completed.stdout.strip().splitlines()[-1])
    assert payload == {
        "semantic_enabled": False,
        "semantic_model": "embedding",
        "high": 0.91,
        "medium": 0.71,
        "reject": 0.41,
        "gap": 0.31,
    }


def test_confidence_orchestration_is_deterministic_across_processes() -> None:
    code = """
import json
from excel_assistant.confidence import orchestrate_query
queries = [
    "what columns are in the workbook",
    "median salary by department",
    "draw a chart of revenue",
    "please summarise the figures",
]
print(json.dumps([
    {
        "query": query,
        "decision": (d := orchestrate_query(query)).decision.value,
        "band": d.band.value,
        "source": d.source.value,
        "intent": d.result.intent.value,
        "warnings": list(d.result.warnings),
    }
    for query in queries
]))
"""
    first = _run(code)
    second = _run(code)
    assert first.returncode == 0, first.stderr
    assert second.returncode == 0, second.stderr
    assert first.stdout.strip() == second.stdout.strip()


def test_step5_does_not_modify_step4_interpretation_contracts() -> None:
    """Step 5 reads NLU results; it must not add fields to Step 3/4 schemas.

    Chart evidence is authored by Step 4, not by the confidence layer.
    """

    from excel_assistant.schemas.nlu import ConfidenceReport, NLUResult

    assert set(NLUResult.model_fields) == {
        "raw_query",
        "preprocessed_query",
        "intent",
        "aggregate_function",
        "entities",
        "conditions",
        "condition_group",
        "sorts",
        "modifiers",
        "lookup",
        "join",
        "chart",
        "pivot",
        "resolutions",
        "traces",
        "layer",
        "warnings",
    }
    assert set(ConfidenceReport.model_fields) == {
        "intent",
        "entity_resolution",
        "schema_validity",
        "required_parameters",
        "ambiguity",
        "intent_top_two_gap",
        "notes",
    }
