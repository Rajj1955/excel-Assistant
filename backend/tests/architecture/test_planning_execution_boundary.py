"""Architecture guards for the validated-plan execution boundary."""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

from excel_assistant.errors import PlanningError
from excel_assistant.formula.generator import _ALLOWED_NODES
from excel_assistant.planning import validation
from excel_assistant.schemas.plan import (
    AggregateNode,
    EmitKind,
    EmitNode,
    FilterNode,
    JoinNode,
    LookupNode,
    OperationPlan,
    ScanNode,
    SortNode,
)
from excel_assistant.schemas.planning import ValidatedPlan, require_validated_plan

pytestmark = pytest.mark.architecture

BACKEND_ROOT = Path(__file__).resolve().parents[2]
PLANNING_ROOT = BACKEND_ROOT / "excel_assistant" / "planning"
EXECUTION_ROOT = BACKEND_ROOT / "excel_assistant" / "execution"
FORMULA_ROOT = BACKEND_ROOT / "excel_assistant" / "formula"


def _imported_plan_nodes(path: Path) -> frozenset[str]:
    tree = ast.parse(path.read_text(encoding="utf-8"))
    return frozenset(
        alias.asname or alias.name
        for node in tree.body
        if isinstance(node, ast.ImportFrom)
        and node.module == "excel_assistant.schemas.plan"
        for alias in node.names
        if alias.name.endswith("Node")
    )


def _python_files(root: Path) -> list[Path]:
    return sorted(root.rglob("*.py")) if root.exists() else []


def _call_name(node: ast.Call) -> str:
    if isinstance(node.func, ast.Name):
        return node.func.id
    if isinstance(node.func, ast.Attribute):
        return node.func.attr
    return ""


def test_planner_and_execution_node_vocabulary_boundaries() -> None:
    phase_one = frozenset(
        {
            "ScanNode",
            "FilterNode",
            "AggregateNode",
            "SortNode",
            "EmitNode",
            "WriteNode",
        }
    )
    phase_two_nodes = phase_one | {"LookupNode", "JoinNode"}
    # Phase 3 admitted ChartNode; Checkpoint 4B adds PivotNode to the planner
    # and independent evaluator. Both remain gated by their phase checks, and
    # formula generation still supports only the Phase 1/2 vocabulary.
    chart_nodes = phase_two_nodes | {"ChartNode"}
    phase_four_nodes = chart_nodes | {"PivotNode"}
    formula_nodes = phase_one | {"LookupNode"}
    later_nodes = frozenset({"PivotNode"})

    assert _imported_plan_nodes(PLANNING_ROOT / "planner.py") == phase_four_nodes
    assert _imported_plan_nodes(EXECUTION_ROOT / "evaluator.py") == phase_four_nodes
    assert _imported_plan_nodes(FORMULA_ROOT / "generator.py") == formula_nodes
    assert {node.__name__ for node in _ALLOWED_NODES} == formula_nodes
    assert not phase_two_nodes & later_nodes
    assert not formula_nodes & later_nodes


def test_evaluator_never_reads_generated_formula_text() -> None:
    tree = ast.parse((EXECUTION_ROOT / "evaluator.py").read_text(encoding="utf-8"))
    offenders: list[str] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.ImportFrom) and (node.module or "").startswith(
            "excel_assistant.formula"
        ):
            offenders.append("formula import")
        if isinstance(node, ast.Call) and _call_name(node) in {
            "generate_formula",
            "generate_formula_spec",
            "lint_formula",
        }:
            offenders.append(_call_name(node))
    assert offenders == []


def test_planning_has_no_dynamic_import_or_hidden_reads() -> None:
    forbidden_calls = {
        "__import__",
        "import_module",
        "open",
        "read_text",
        "read_bytes",
        "load_workbook",
    }
    offenders: list[str] = []
    for path in _python_files(PLANNING_ROOT):
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if isinstance(node, ast.Call) and _call_name(node) in forbidden_calls:
                offenders.append(f"{path.name}: {_call_name(node)}()")
            if (
                isinstance(node, ast.Attribute)
                and isinstance(node.value, ast.Name)
                and node.value.id == "os"
                and node.attr == "environ"
            ):
                offenders.append(f"{path.name}: os.environ")
    assert offenders == []


def test_planning_has_no_dynamic_formula_or_writer_dispatch() -> None:
    dynamic_names = {
        "generate_formula",
        "make_formula",
        "render_formula",
        "save",
        "write_text",
        "write_bytes",
        "unlink",
    }
    offenders: list[str] = []
    for path in _python_files(PLANNING_ROOT):
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if not isinstance(node, ast.Call) or len(node.args) != 1:
                continue
            argument = node.args[0]
            if isinstance(argument, ast.Constant) and argument.value in dynamic_names:
                offenders.append(f"{path.name}: dynamic {argument.value!r}")
    assert offenders == []


def test_execution_package_never_accepts_a_raw_operation_plan() -> None:
    offenders: list[str] = []
    for path in _python_files(EXECUTION_ROOT):
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if not isinstance(node, ast.arg) or node.annotation is None:
                continue
            annotation = ast.unparse(node.annotation)
            if annotation in {"OperationPlan", "schemas.plan.OperationPlan"}:
                offenders.append(f"{path.name}: {node.arg}: {annotation}")
    assert offenders == []


def test_execution_boundary_helper_rejects_unvalidated_plans() -> None:
    raw = OperationPlan(
        plan_id="plan-test",
        query="test",
        nodes=(
            ScanNode(id="scan1", sheet="Employees"),
            EmitNode(id="emit1", source_node="scan1"),
        ),
    )
    with pytest.raises(PlanningError) as info:
        require_validated_plan(raw)
    assert info.value.details["reason"] == "invalid-plan"

    # A raw plan cannot masquerade as a validated plan through structural typing.
    assert not isinstance(raw, ValidatedPlan)


def test_emit_source_capabilities_match_the_phase_shape_matrix() -> None:
    """The validator's source kinds mirror evaluator frames/scalar storage."""

    assert validation._SCALAR_SOURCE_TYPES == (AggregateNode,)
    assert validation._TABLE_SOURCE_TYPES == (
        ScanNode,
        FilterNode,
        AggregateNode,
        SortNode,
    )
    assert set(validation._EMIT_SOURCE_TYPES) == set(EmitKind)
    assert validation._EMIT_SOURCE_TYPES[EmitKind.VALUE] == (
        AggregateNode,
        LookupNode,
    )
    assert validation._EMIT_SOURCE_TYPES[EmitKind.TABLE] == (
        *validation._TABLE_SOURCE_TYPES,
        JoinNode,
    )
    assert (
        validation._EMIT_SOURCE_TYPES[EmitKind.FORMULA]
        == validation._SCALAR_SOURCE_TYPES
    )
    assert not set(validation._LOOKUP_VALUE_SOURCE_TYPES) & set(
        validation._EMIT_SOURCE_TYPES[EmitKind.FORMULA]
    )
    assert set(validation._EMIT_SOURCE_TYPES[EmitKind.FORMULA]).issubset(
        set(validation._TABLE_SOURCE_TYPES)
    )
