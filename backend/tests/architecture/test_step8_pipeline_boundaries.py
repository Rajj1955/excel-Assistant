"""Architecture guards for the Step 8 end-to-end pipeline."""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

pytestmark = pytest.mark.architecture

BACKEND_ROOT = Path(__file__).resolve().parents[2]
PACKAGE_ROOT = BACKEND_ROOT / "excel_assistant"


def _forbidden_network_modules() -> frozenset[str]:
    return frozenset(
        {"fastapi", "flask", "uvicorn", "starlette", "requests", "httpx", "aiohttp"}
    )


def test_pipeline_preserves_the_validated_handoff() -> None:
    source = (PACKAGE_ROOT / "pipeline.py").read_text(encoding="utf-8")
    tree = ast.parse(source)
    offenders: list[str] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Attribute):
            if node.func.attr == "issue":
                offenders.append("ValidatedPlan.issue call")
        if isinstance(node, ast.arg) and node.annotation is not None:
            if ast.unparse(node.annotation) == "OperationPlan":
                offenders.append(f"raw plan argument: {node.arg}")
    assert offenders == []
    assert "validated_plan_from_outcome" in source
    assert "execute_validated_plan_detailed" in source
    assert "except Exception" not in source


def test_pipeline_does_not_import_nlu_directly() -> None:
    source = (PACKAGE_ROOT / "pipeline.py").read_text(encoding="utf-8")
    tree = ast.parse(source)
    for node in ast.walk(tree):
        if isinstance(node, ast.ImportFrom):
            assert not (node.module or "").startswith("excel_assistant.nlu")
        elif isinstance(node, ast.Import):
            for alias in node.names:
                assert not alias.name.startswith("excel_assistant.nlu")


def test_cli_has_an_execution_command_but_no_http_surface() -> None:
    cli_source = (PACKAGE_ROOT / "cli.py").read_text(encoding="utf-8")
    tree = ast.parse(cli_source)
    commands = {
        node.args[0].value
        for node in ast.walk(tree)
        if isinstance(node, ast.Call)
        and isinstance(node.func, ast.Attribute)
        and node.func.attr == "add_parser"
        and node.args
        and isinstance(node.args[0], ast.Constant)
        and isinstance(node.args[0].value, str)
    }
    assert "run" in commands

    forbidden = _forbidden_network_modules()
    for path in PACKAGE_ROOT.rglob("*.py"):
        source = path.read_text(encoding="utf-8")
        module_tree = ast.parse(source)
        for node in ast.walk(module_tree):
            names: list[str] = []
            if isinstance(node, ast.Import):
                names.extend(alias.name for alias in node.names)
            elif isinstance(node, ast.ImportFrom):
                names.append(node.module or "")
            for name in names:
                assert name.split(".")[0] not in forbidden, f"{path.name}: {name}"


def test_no_pipeline_file_outside_the_public_module() -> None:
    paths = sorted(PACKAGE_ROOT.rglob("pipeline.py"))
    assert [path.name for path in paths] == ["pipeline.py"]
