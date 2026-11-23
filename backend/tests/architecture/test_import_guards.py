"""Structural guards: offline defaults, light imports, layer separation."""

from __future__ import annotations

import ast
import json
import os
import subprocess
import sys
from pathlib import Path

import pytest

pytestmark = pytest.mark.architecture

BACKEND_ROOT = Path(__file__).resolve().parents[2]
PACKAGE_ROOT = BACKEND_ROOT / "excel_assistant"
OFFLINE_VARS = {
    "HF_HUB_OFFLINE",
    "TRANSFORMERS_OFFLINE",
    "HF_HUB_DISABLE_TELEMETRY",
    "HF_HUB_DISABLE_IMPLICIT_TOKEN",
    "TOKENIZERS_PARALLELISM",
}


def run_python(code: str) -> subprocess.CompletedProcess[str]:
    env = {key: value for key, value in os.environ.items() if key not in OFFLINE_VARS}
    env["PYTHONPATH"] = str(BACKEND_ROOT)
    return subprocess.run(
        [sys.executable, "-c", code],
        cwd=BACKEND_ROOT,
        env=env,
        capture_output=True,
        text=True,
        timeout=180,
        check=False,
    )


def test_import_is_light_and_offline() -> None:
    code = """
import json, os, sys
import excel_assistant
print(json.dumps({
    "version": excel_assistant.__version__,
    "spacy": "spacy" in sys.modules,
    "sentence_transformers": "sentence_transformers" in sys.modules,
    "torch": "torch" in sys.modules,
    "pandas": "pandas" in sys.modules,
    "hf_offline": os.environ.get("HF_HUB_OFFLINE"),
    "transformers_offline": os.environ.get("TRANSFORMERS_OFFLINE"),
    "telemetry_off": os.environ.get("HF_HUB_DISABLE_TELEMETRY"),
}))
"""
    result = run_python(code)
    assert result.returncode == 0, result.stderr
    payload = json.loads(result.stdout.strip().splitlines()[-1])

    assert payload["version"] == "0.1.0"
    assert payload["spacy"] is False
    assert payload["sentence_transformers"] is False
    assert payload["torch"] is False
    assert payload["pandas"] is False
    assert payload["hf_offline"] == "1"
    assert payload["transformers_offline"] == "1"
    assert payload["telemetry_off"] == "1"


def test_cli_version(tmp_path: Path) -> None:
    env = os.environ.copy()
    env["PYTHONPATH"] = str(BACKEND_ROOT)
    result = subprocess.run(
        [sys.executable, "-m", "excel_assistant.cli", "version"],
        cwd=BACKEND_ROOT,
        env=env,
        capture_output=True,
        text=True,
        timeout=180,
        check=False,
    )
    assert result.returncode == 0, result.stderr
    assert result.stdout.strip() == "0.1.0"


def test_execution_layer_does_not_import_nlu() -> None:
    execution_dir = PACKAGE_ROOT / "execution"
    offenders: list[str] = []
    for path in execution_dir.rglob("*.py"):
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if isinstance(node, ast.ImportFrom) and node.module:
                if node.module.startswith("excel_assistant.nlu"):
                    offenders.append(f"{path.name}: from {node.module}")
            elif isinstance(node, ast.Import):
                for alias in node.names:
                    if alias.name.startswith("excel_assistant.nlu"):
                        offenders.append(f"{path.name}: import {alias.name}")
    assert offenders == []


def test_bundled_function_registry_exists() -> None:
    path = BACKEND_ROOT / "data" / "excel_functions.json"
    assert path.exists()
    payload = json.loads(path.read_text(encoding="utf-8"))
    assert payload["version"] == 1
    assert len(payload["functions"]) >= 140


def test_package_contains_a_real_end_to_end_pipeline() -> None:
    """Step 8 may ship a pipeline only if it joins the real stages."""

    path = PACKAGE_ROOT / "pipeline.py"
    assert path.exists(), "Step 8 must provide the real end-to-end pipeline"
    source = path.read_text(encoding="utf-8")
    assert len(source.strip()) > 500
    for required in (
        "orchestrate_query",
        "plan_operation",
        "validated_plan_from_outcome",
        "execute_validated_plan",
        "load_workbook_schema",
    ):
        assert required in source, f"pipeline does not use {required}"
    tree = ast.parse(source)
    offenders: list[str] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.ImportFrom) and (node.module or "").startswith(
            "excel_assistant.nlu"
        ):
            offenders.append(f"direct NLU import: {node.module}")
    assert offenders == []
