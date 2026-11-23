"""JSON round-trip guarantees for every public contract.

Every contract that crosses a process, session or storage boundary must survive
``model_dump(mode="json")`` -> ``model_validate`` unchanged. These tests are the
executable form of acceptance criterion A1 (contracts round-trip).
"""

from __future__ import annotations

import pytest

from excel_assistant.enums import (
    EngineTag,
    FormulaCompatibility,
    RecalcState,
    WritePolicy,
)
from excel_assistant.schemas.api import AssistantResponse, ResponseStatus
from excel_assistant.schemas.dialogue import (
    ClarificationKind,
    ClarificationRequest,
    PendingClarification,
    QuickReply,
    SessionState,
)
from excel_assistant.schemas.execution import (
    AuditEntry,
    ExecutionResult,
    ExecutionStatus,
    FidelityFinding,
    FidelityReport,
    FidelityRisk,
    FormulaSpec,
    IndependentValue,
    SourceFormulaCell,
    SourceIntegrityReport,
)
from excel_assistant.schemas.nlu import (
    AggregateFunction,
    ConfidenceReport,
    DetectedEntity,
    EntityKind,
    Intent,
    NLUResult,
)
from excel_assistant.schemas.plan import AggregateNode, EmitNode, OperationPlan, ScanNode
from excel_assistant.schemas.workbook import ColumnMeta, ColumnType, SheetMeta, WorkbookSchema

pytestmark = pytest.mark.unit


def round_trip(model):
    payload = model.model_dump(mode="json")
    restored = type(model).model_validate(payload)
    assert restored == model
    return payload


def test_confidence_report_has_exactly_five_dimensions() -> None:
    dimensions = {
        "intent",
        "entity_resolution",
        "schema_validity",
        "required_parameters",
        "ambiguity",
    }
    assert set(ConfidenceReport.model_fields) == dimensions | {
        "intent_top_two_gap",
        "notes",
    }


def test_workbook_contract_round_trip() -> None:
    column = ColumnMeta(
        key="Employees!C",
        sheet="Employees",
        column_letter="C",
        index=2,
        header_path=("Q1", "Salary"),
        header_original="Q1 | Salary",
        header_normalized="q1 | salary",
        data_type=ColumnType.NUMERIC,
        is_merged=True,
        fill_forward_applied=True,
        samples=(100.0, 250.5),
    )
    schema = WorkbookSchema(
        workbook_id="wb-001",
        path="hr.xlsx",
        sheets=(
            SheetMeta(
                name="Employees",
                index=0,
                columns=(column,),
                row_count=2,
                column_count=1,
            ),
        ),
    )
    payload = round_trip(schema)
    assert payload["sheets"][0]["columns"][0]["header_path"] == ["Q1", "Salary"]


def test_nlu_contract_round_trip() -> None:
    result = NLUResult(
        raw_query="average salary",
        intent=Intent.AGGREGATE,
        aggregate_function=AggregateFunction.AVERAGE,
        entities=(DetectedEntity(kind=EntityKind.COLUMN, raw_text="salary"),),
    )
    round_trip(result)


def test_plan_contract_round_trip() -> None:
    plan = OperationPlan(
        plan_id="plan-1",
        query="total salary",
        nodes=(
            ScanNode(id="n1", sheet="Employees"),
            AggregateNode(
                id="n2",
                function=AggregateFunction.SUM,
                field={"key": "Employees!C", "sheet": "Employees", "header": "Salary"},
            ),
            EmitNode(id="n3", source_node="n2"),
        ),
    )
    round_trip(plan)


def test_dialogue_contracts_round_trip() -> None:
    request = ClarificationRequest(
        session_id="s-1",
        message="Which column?",
        quick_replies=(QuickReply(label="Salary", value="Employees!C"),),
        kind=ClarificationKind.COLUMN_DISAMBIGUATION,
    )
    round_trip(request)

    session = SessionState(session_id="s-1").with_pending(
        PendingClarification(
            kind=ClarificationKind.SOURCE_INTEGRITY,
            original_query="sum salary",
            options=(QuickReply(label="Proceed as blank", value="blank"),),
        )
    )
    round_trip(session)


def test_execution_contracts_round_trip() -> None:
    formula = FormulaSpec(
        formula="=SUM(Employees!C2:C10)",
        target_sheet="Assistant Results",
        target_cell="B2",
        functions_used=("SUM",),
        compatibility=FormulaCompatibility.MODERN,
    )
    value = IndependentValue(value=1234.5, engine=EngineTag.PANDAS_INDEPENDENT)
    audit = AuditEntry(
        plan_id="plan-1",
        ast_hash="deadbeef",
        source_path="hr.xlsx",
        output_path="hr_assistant.xlsx",
        write_policy=WritePolicy.COPY_ONLY,
        formula=formula.formula,
        independent_value=value,
    )
    result = ExecutionResult(
        status=ExecutionStatus.OK,
        message="computed",
        formula=formula,
        value=value,
        output_path="hr_assistant.xlsx",
        audit=audit,
    )
    round_trip(result)
    assert result.recalc_state is RecalcState.PENDING

    round_trip(
        FidelityReport(
            path="hr.xlsx",
            findings=(
                FidelityFinding(
                    risk=FidelityRisk.PIVOT_CACHE,
                    parts=("xl/pivotCache/pivotCacheDefinition1.xml",),
                    impact="Pivot cache may be lost",
                ),
            ),
        )
    )
    round_trip(
        SourceIntegrityReport(
            path="hr.xlsx",
            uncached_formula_cells=(
                SourceFormulaCell(sheet="Employees", cell="D2", formula="=B2*C2"),
            ),
        )
    )


def test_api_response_round_trip() -> None:
    response = AssistantResponse(
        session_id="s-1",
        status=ResponseStatus.OK,
        message="ok",
        data={"value": 3},
        warnings=("informational",),
    )
    round_trip(response)
