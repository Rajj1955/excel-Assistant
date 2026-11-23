"""Architecture guards for the Step 7 execution implementation."""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

pytestmark = pytest.mark.architecture

BACKEND_ROOT = Path(__file__).resolve().parents[2]
PACKAGE_ROOT = BACKEND_ROOT / "excel_assistant"
EXECUTION_ROOT = PACKAGE_ROOT / "execution"
FORMULA_ROOT = PACKAGE_ROOT / "formula"


def _python_files(root: Path) -> list[Path]:
    return sorted(root.rglob("*.py")) if root.exists() else []


def _call_name(node: ast.Call) -> str:
    if isinstance(node.func, ast.Name):
        return node.func.id
    if isinstance(node.func, ast.Attribute):
        return node.func.attr
    return ""


def test_step7_modules_are_real_implementations() -> None:
    for relative in (
        "execution/executor.py",
        "execution/evaluator.py",
        "execution/preflight.py",
        "execution/writer.py",
        "formula/generator.py",
    ):
        path = PACKAGE_ROOT / relative
        assert path.exists(), f"missing Step 7 module: {relative}"
        assert len(path.read_text(encoding="utf-8").strip()) > 200


def test_execution_sources_never_declare_a_raw_plan_or_nlu_import() -> None:
    offenders: list[str] = []
    for path in _python_files(EXECUTION_ROOT):
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if isinstance(node, ast.ImportFrom):
                module = node.module or ""
                if module.startswith("excel_assistant.nlu"):
                    offenders.append(f"{path.name}: nlu import")
                if module.endswith("schemas.plan"):
                    for alias in node.names:
                        if alias.name == "OperationPlan":
                            offenders.append(f"{path.name}: raw plan import")
            elif isinstance(node, ast.Import):
                for alias in node.names:
                    if alias.name.startswith("excel_assistant.nlu"):
                        offenders.append(f"{path.name}: nlu import")
            elif isinstance(node, ast.arg) and node.annotation is not None:
                annotation = ast.unparse(node.annotation)
                if annotation in {"OperationPlan", "schemas.plan.OperationPlan"}:
                    offenders.append(f"{path.name}: {node.arg}: raw plan annotation")
    assert offenders == []


def test_execution_sources_never_use_the_public_token_minting_helper() -> None:
    forbidden_imports = {
        "issue_validated_plan",
        "_issue_validated_plan",
        "_VALIDATION_PROOF",
    }
    offenders: list[str] = []
    for root in (EXECUTION_ROOT, FORMULA_ROOT):
        for path in _python_files(root):
            tree = ast.parse(path.read_text(encoding="utf-8"))
            for node in ast.walk(tree):
                if isinstance(node, ast.ImportFrom):
                    for alias in node.names:
                        if alias.name in forbidden_imports:
                            offenders.append(f"{path.name}: import {alias.name}")
                elif isinstance(node, ast.Call) and _call_name(node) == "issue":
                    target = ast.unparse(node.func.value) if isinstance(node.func, ast.Attribute) else ""
                    if target == "ValidatedPlan" or target.endswith(".ValidatedPlan"):
                        offenders.append(f"{path.name}: ValidatedPlan.issue call")
    assert offenders == []


def test_every_public_plan_entry_point_calls_the_admission_gate() -> None:
    required = {
        "execution/executor.py": (
            "execute_validated_plan",
            "execute_validated_plan_detailed",
            "execute_validated_plan_from_path",
            "execute_planned_outcome",
            "preflight_validated_plan",
        ),
        "execution/evaluator.py": ("evaluate_plan", "evaluate_plan_from_path"),
        "formula/generator.py": ("generate_formula",),
    }
    for relative, names in required.items():
        tree = ast.parse((PACKAGE_ROOT / relative).read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if not isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
                continue
            if node.name not in names:
                continue
            calls = {
                call
                for child in ast.walk(node)
                if isinstance(child, ast.Call)
                for call in (_call_name(child),)
            }
            assert (
                "require_validated_plan" in calls
                or "validated_plan_from_outcome" in calls
            ), f"{relative}:{node.name} does not call the admission gate"
            assert (
                "require_validation_issued_plan" in calls
            ), f"{relative}:{node.name} does not call the provenance gate"


def test_only_writer_mutates_workbook_files() -> None:
    forbidden = {
        "save",
        "os.replace",
        "replace",
        "write_text",
        "write_bytes",
        "mkdir",
        "unlink",
        "copy2",
    }
    offenders: list[str] = []
    for path in _python_files(EXECUTION_ROOT):
        if path.name == "writer.py":
            continue
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if isinstance(node, ast.Call) and _call_name(node) in forbidden:
                offenders.append(f"{path.name}: {_call_name(node)}()")
    assert offenders == []


def test_formula_package_does_not_execute_or_write() -> None:
    forbidden_names = {"load_workbook", "save", "write_text", "mkdir"}
    offenders: list[str] = []
    for path in _python_files(FORMULA_ROOT):
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if not isinstance(node, ast.Call):
                continue
            name = _call_name(node)
            if name in forbidden_names:
                offenders.append(f"{path.name}: {name}()")
            if (
                name == "replace"
                and isinstance(node.func, ast.Attribute)
                and isinstance(node.func.value, ast.Name)
                and node.func.value.id == "os"
            ):
                offenders.append(f"{path.name}: os.replace()")
    assert offenders == []
