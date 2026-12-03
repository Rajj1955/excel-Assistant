"""Architecture guards for the Step 9 Streamlit frontend.

The frontend is a thin consumer of the public pipeline facade. These guards
fail if it ever grows a second interpretation, planning, validation or
execution path.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

pytestmark = pytest.mark.architecture

REPO_ROOT = Path(__file__).resolve().parents[3]
FRONTEND_ROOT = REPO_ROOT / "frontend"
PACKAGE_ROOT = REPO_ROOT / "backend" / "excel_assistant"

FORBIDDEN_IMPORT_PREFIXES = (
    "excel_assistant.nlu",
    "excel_assistant.planning",
    "excel_assistant.validation",
    "excel_assistant.execution",
    "excel_assistant.workbook",
    "excel_assistant.semantic",
)
FORBIDDEN_STAGE_NAMES = frozenset(
    {"nlu", "planning", "validation", "execution", "workbook", "semantic"}
)
FORBIDDEN_THIRD_PARTY = frozenset(
    {
        "openpyxl",
        "pandas",
        "numpy",
        "xlsxwriter",
        "xlrd",
        "pyxlsb",
        "python_calamine",
        "calamine",
        "odf",
        "importlib",
    }
)
ALLOWED_APP_BACKEND_IMPORTS = frozenset(
    {
        "excel_assistant.config",
        "excel_assistant.schemas.api",
        "excel_assistant.schemas.workbook",
    }
)


def _frontend_sources() -> list[Path]:
    return sorted(FRONTEND_ROOT.rglob("*.py"))


def _imports(source: str) -> list[str]:
    tree = ast.parse(source)
    names: list[str] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            names.extend(alias.name for alias in node.names)
        elif isinstance(node, ast.ImportFrom) and node.level == 0:
            names.append(node.module or "")
    return names


def _forbidden_imports(source: str) -> list[str]:
    """Find static and obvious dynamic imports that bypass the facade."""

    tree = ast.parse(source)
    offenders: list[str] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                if alias.name.startswith(FORBIDDEN_IMPORT_PREFIXES):
                    offenders.append(alias.name)
        elif isinstance(node, ast.ImportFrom) and node.level == 0:
            module = node.module or ""
            if module.startswith(FORBIDDEN_IMPORT_PREFIXES):
                offenders.append(module)
            if module == "excel_assistant":
                for alias in node.names:
                    if alias.name in FORBIDDEN_STAGE_NAMES:
                        offenders.append(f"excel_assistant.{alias.name}")
        elif isinstance(node, ast.Name) and node.id == "__import__":
            offenders.append("__import__")
    return offenders


def test_frontend_package_contains_only_the_thin_ui() -> None:
    relative = {
        path.relative_to(FRONTEND_ROOT).as_posix() for path in _frontend_sources()
    }
    assert relative == {"__init__.py", "app.py", "service.py"}


def test_frontend_never_imports_internal_pipeline_stages() -> None:
    offenders: list[str] = []
    for path in _frontend_sources():
        for name in _forbidden_imports(path.read_text(encoding="utf-8")):
            offenders.append(f"{path.name}: {name}")
    assert offenders == []


def test_frontend_never_reads_or_writes_workbooks_directly() -> None:
    offenders: list[str] = []
    for path in _frontend_sources():
        for name in _imports(path.read_text(encoding="utf-8")):
            if name.split(".")[0] in FORBIDDEN_THIRD_PARTY:
                offenders.append(f"{path.name}: {name}")
    assert offenders == []


def test_service_module_is_streamlit_free_and_calls_run_query_once() -> None:
    source = (FRONTEND_ROOT / "service.py").read_text(encoding="utf-8")
    tree = ast.parse(source)

    imported = _imports(source)
    assert not any(name.split(".")[0] == "streamlit" for name in imported)

    run_query_references = [
        node
        for node in ast.walk(tree)
        if isinstance(node, ast.Name) and node.id == "run_query"
    ]
    assert len(run_query_references) == 1

    pipeline_from_imports = [
        node
        for node in ast.walk(tree)
        if isinstance(node, ast.ImportFrom)
        and node.module == "excel_assistant.pipeline"
    ]
    assert len(pipeline_from_imports) == 1
    # The public facade also exposes the pure clarification-cancellation
    # lifecycle used by the Streamlit cancel button. It is not a second
    # execution path: only ``run_query`` may execute the assistant.
    assert [alias.name for alias in pipeline_from_imports[0].names] == [
        "cancel_clarification",
        "run_query",
    ]
    assert not any(
        isinstance(node, ast.Import)
        and any(
            alias.name.startswith("excel_assistant.pipeline")
            for alias in node.names
        )
        for node in ast.walk(tree)
    )

    from excel_assistant.pipeline import run_query

    assert run_query.__module__ == "excel_assistant.pipeline"


def test_app_entry_point_delegates_to_the_service_layer() -> None:
    source = (FRONTEND_ROOT / "app.py").read_text(encoding="utf-8")
    tree = ast.parse(source)

    names = {node.id for node in ast.walk(tree) if isinstance(node, ast.Name)}
    attributes = {node.attr for node in ast.walk(tree) if isinstance(node, ast.Attribute)}
    assert "run_assistant" in names
    assert "run_query" not in names
    assert "run_query" not in attributes

    for node in ast.walk(tree):
        if isinstance(node, ast.ImportFrom):
            module = node.module or ""
            if module.startswith("excel_assistant"):
                assert module in ALLOWED_APP_BACKEND_IMPORTS, module
            if module == "excel_assistant":
                assert all(alias.name != "pipeline" for alias in node.names)
        if isinstance(node, ast.Import):
            assert all(
                not alias.name.startswith("excel_assistant.pipeline")
                for alias in node.names
            )


def test_the_backend_package_never_imports_the_frontend() -> None:
    offenders: list[str] = []
    for path in PACKAGE_ROOT.rglob("*.py"):
        for name in _imports(path.read_text(encoding="utf-8")):
            if name == "frontend" or name.startswith("frontend."):
                offenders.append(f"{path.name}: {name}")
    assert offenders == []
