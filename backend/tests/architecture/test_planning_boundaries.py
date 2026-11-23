"""Structural guards for the Step 6 planning boundary."""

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
PLANNING_ROOT = BACKEND_ROOT / "excel_assistant" / "planning"

FORBIDDEN_IMPORT_PREFIXES = (
    "excel_assistant.execution",
    "excel_assistant.formula",
    "excel_assistant.workbook",
    "excel_assistant.nlu.conditions",
    "excel_assistant.nlu.entities",
    "excel_assistant.nlu.preprocessing",
    "excel_assistant.nlu.rules",
    "openpyxl",
    "xlsxwriter",
    "pandas",
    "spacy",
    "sentence_transformers",
    "torch",
    "requests",
    "urllib",
    "httpx",
    "socket",
)
FORBIDDEN_CALL_NAMES = {
    "interpret_query",
    "preprocess_query",
    "extract_entities",
    "parse_condition",
    "generate_formula",
    "make_formula",
    "render_formula",
}
FORBIDDEN_WRITE_ATTRS = {"save", "write_text", "write_bytes", "mkdir", "unlink"}


def _source_files():
    return sorted(PLANNING_ROOT.rglob("*.py"))


def _imported_modules(tree: ast.AST) -> list[str]:
    names: list[str] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.ImportFrom) and node.module:
            names.append(node.module)
        elif isinstance(node, ast.Import):
            names.extend(alias.name for alias in node.names)
    return names


def _call_names(tree: ast.AST) -> list[str]:
    names: list[str] = []
    for node in ast.walk(tree):
        if not isinstance(node, ast.Call):
            continue
        if isinstance(node.func, ast.Name):
            names.append(node.func.id)
        elif isinstance(node.func, ast.Attribute):
            names.append(node.func.attr)
    return names


def test_planning_package_has_no_execution_or_heavy_imports() -> None:
    offenders: list[str] = []
    for path in _source_files():
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for module in _imported_modules(tree):
            if module.startswith(FORBIDDEN_IMPORT_PREFIXES):
                offenders.append(f"{path.name}: {module}")
    assert offenders == []


def test_planning_package_has_no_hidden_file_writes() -> None:
    offenders: list[str] = []
    for path in _source_files():
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if not isinstance(node, ast.Call):
                continue
            if isinstance(node.func, ast.Name) and node.func.id == "open":
                offenders.append(f"{path.name}: open()")
            if isinstance(node.func, ast.Attribute) and node.func.attr in FORBIDDEN_WRITE_ATTRS:
                offenders.append(f"{path.name}: {node.func.attr}()")
    assert offenders == []


def test_planner_never_reinterprets_the_query_or_builds_formula_text() -> None:
    offenders: list[str] = []
    for path in _source_files():
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for name in _call_names(tree):
            if name in FORBIDDEN_CALL_NAMES:
                offenders.append(f"{path.name}: {name}()")
        for node in ast.walk(tree):
            if isinstance(node, ast.Constant) and isinstance(node.value, str):
                upper = node.value.upper()
                if "=SUM(" in upper or "=AVERAGE(" in upper or "=IF(" in upper:
                    offenders.append(f"{path.name}: formula literal")
    assert offenders == []


def test_planning_defines_no_private_ast_node_classes() -> None:
    offenders: list[str] = []
    for path in _source_files():
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if not isinstance(node, ast.ClassDef):
                continue
            bases = {
                base.id
                for base in node.bases
                if isinstance(base, ast.Name)
            }
            bases.update(
                base.attr
                for base in node.bases
                if isinstance(base, ast.Attribute)
            )
            if "BaseModel" in bases:
                offenders.append(f"{path.name}: {node.name}")
    assert offenders == []


def test_importing_planning_is_light_and_offline() -> None:
    code = """
import json, os, sys
import excel_assistant.planning as planning
print(json.dumps({
    "exports": len(planning.__all__),
    "spacy": "spacy" in sys.modules,
    "sentence_transformers": "sentence_transformers" in sys.modules,
    "torch": "torch" in sys.modules,
    "pandas": "pandas" in sys.modules,
    "openpyxl": "openpyxl" in sys.modules,
    "hf_offline": os.environ.get("HF_HUB_OFFLINE"),
}))
"""
    env = os.environ.copy()
    env["PYTHONPATH"] = str(BACKEND_ROOT)
    result = subprocess.run(
        [sys.executable, "-c", code],
        cwd=BACKEND_ROOT,
        env=env,
        capture_output=True,
        text=True,
        timeout=180,
        check=False,
    )
    assert result.returncode == 0, result.stderr
    payload = json.loads(result.stdout.strip().splitlines()[-1])
    assert payload["exports"] >= 8
    assert payload["spacy"] is False
    assert payload["sentence_transformers"] is False
    assert payload["torch"] is False
    assert payload["pandas"] is False
    assert payload["openpyxl"] is False
    assert payload["hf_offline"] == "1"
