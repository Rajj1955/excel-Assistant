"""Shared fixtures for Step 6 planning tests (not collected by pytest)."""

from __future__ import annotations

from typing import Any

from excel_assistant.config import AppConfig
from excel_assistant.enums import Decision
from excel_assistant.schemas.confidence import (
    ConfidenceBand,
    ConfidenceDecision,
    ConfidenceSource,
)
from excel_assistant.schemas.nlu import (
    AggregateFunction,
    ChartKind,
    ChartSpec,
    ConditionSpec,
    ConfidenceReport,
    DetectedEntity,
    EntityKind,
    Intent,
    NLUResult,
    OutputMode,
    PivotSpec,
    PivotTotalsSpec,
    PivotValueSpec,
    SortDirection,
    SortSpec,
)
from excel_assistant.schemas.workbook import (
    ColumnMeta,
    ColumnType,
    SheetMeta,
    WorkbookSchema,
)


def make_column(
    letter: str,
    header: str,
    column_type: ColumnType = ColumnType.TEXT,
    *,
    sheet: str = "Employees",
    index: int = 0,
) -> ColumnMeta:
    return ColumnMeta(
        key=f"{sheet}!{letter}",
        sheet=sheet,
        column_letter=letter,
        index=index,
        header_path=(header,),
        header_original=header,
        header_normalized=header.lower(),
        data_type=column_type,
    )


def make_schema(
    columns: tuple[ColumnMeta, ...] | None = None,
    *,
    sheet_name: str = "Employees",
    workbook_id: str = "book-id",
    workbook_hash: str = "a" * 64,
) -> WorkbookSchema:
    columns = columns or (
        make_column("A", "salary", ColumnType.NUMERIC, index=0),
        make_column("B", "region", ColumnType.TEXT, index=1),
        make_column("C", "department", ColumnType.TEXT, index=2),
    )
    return WorkbookSchema(
        workbook_id=workbook_id,
        workbook_hash=workbook_hash,
        path="book.xlsx",
        sheets=(
            SheetMeta(
                name=sheet_name,
                index=0,
                columns=tuple(
                    column.model_copy(
                        update={
                            "sheet": sheet_name,
                            "key": f"{sheet_name}!{column.column_letter}",
                        }
                    )
                    for column in columns
                ),
                row_count=10,
            ),
        ),
    )


def make_entity(
    text: str,
    *,
    kind: EntityKind = EntityKind.COLUMN,
    confidence: float = 0.95,
    value: str | None = None,
) -> DetectedEntity:
    return DetectedEntity(
        kind=kind,
        raw_text=text,
        value=value if value is not None else text,
        confidence=confidence,
    )


def make_condition(
    field: str,
    operator: object,
    value: object = None,
    *,
    values: tuple[object, ...] = (),
    upper_value: object = None,
    entity_confidence: float = 0.95,
) -> ConditionSpec:
    return ConditionSpec(
        field=make_entity(field, confidence=entity_confidence),
        operator=operator,  # type: ignore[arg-type]
        value=value,  # type: ignore[arg-type]
        values=values,  # type: ignore[arg-type]
        upper_value=upper_value,  # type: ignore[arg-type]
    )


def make_result(
    intent: Intent,
    *,
    raw_query: str = "test query",
    aggregate_function: AggregateFunction | None = None,
    entities: tuple[DetectedEntity, ...] = (),
    conditions: tuple[ConditionSpec, ...] = (),
    condition_group: Any = None,
    sorts: tuple[SortSpec, ...] = (),
    warnings: tuple[str, ...] = (),
    resolutions: tuple[Any, ...] = (),
) -> NLUResult:
    return NLUResult(
        raw_query=raw_query,
        intent=intent,
        aggregate_function=aggregate_function,
        entities=entities,
        conditions=conditions,
        condition_group=condition_group,
        sorts=sorts,
        resolutions=resolutions,
        warnings=warnings,
    )


def make_chart_result(
    query: str = "create a bar chart of salary by department",
    *,
    chart_type: ChartKind | None = ChartKind.BAR,
    category: str | None = "department",
    values: tuple[str, ...] = ("salary",),
    title: str | None = None,
    warnings: tuple[str, ...] = (),
) -> NLUResult:
    """Build rules-shaped chart evidence for planner/validator tests."""

    spec = ChartSpec(
        chart_type=chart_type,
        category_field=(
            make_entity(category) if category is not None else None
        ),
        value_fields=tuple(make_entity(value) for value in values),
        title=title,
        warnings=warnings,
    )
    return make_result(
        Intent.CREATE_CHART,
        raw_query=query,
        warnings=warnings,
    ).model_copy(update={"chart": spec})


def make_pivot_result(
    query: str = "pivot sum of salary by department",
    *,
    rows: tuple[str, ...] = ("department",),
    columns: tuple[str, ...] = (),
    values: tuple[tuple[str, AggregateFunction | None], ...] = (
        ("salary", AggregateFunction.SUM),
    ),
    filters: tuple[ConditionSpec, ...] = (),
    totals: PivotTotalsSpec | None = None,
    output_mode: OutputMode | None = None,
    warnings: tuple[str, ...] = (),
    aggregate_function: AggregateFunction | None = None,
) -> NLUResult:
    """Build rules-shaped Phase 4 pivot evidence for planner tests."""

    spec = PivotSpec(
        rows=tuple(make_entity(item) for item in rows),
        columns=tuple(make_entity(item) for item in columns),
        values=tuple(
            PivotValueSpec(field=make_entity(field), function=function)
            for field, function in values
        ),
        filters=filters,
        totals=totals or PivotTotalsSpec(),
        output_mode=output_mode,
        warnings=warnings,
    )
    result = make_result(
        Intent.PIVOT_SUMMARY,
        raw_query=query,
        aggregate_function=aggregate_function,
        conditions=filters,
        warnings=warnings,
    )
    return result.model_copy(update={"pivot": spec})


def make_report() -> ConfidenceReport:
    return ConfidenceReport(
        intent=0.99,
        entity_resolution=1.0,
        schema_validity=1.0,
        required_parameters=1.0,
        ambiguity=0.0,
    )


def make_decision(
    result: NLUResult,
    *,
    decision: Decision = Decision.PROCEED,
    source: ConfidenceSource = ConfidenceSource.RULES,
    reasons: tuple[str, ...] = ("test decision",),
    band: ConfidenceBand = ConfidenceBand.HIGH,
    model_prediction: Any = None,
) -> ConfidenceDecision:
    return ConfidenceDecision(
        raw_query=result.raw_query,
        result=result,
        confidence=make_report(),
        decision=decision,
        band=band,
        source=source,
        reasons=reasons,
        model_prediction=model_prediction,
    )


def config_with_phase(config: AppConfig, phase: int) -> AppConfig:
    return config.model_copy(
        update={"phase": config.phase.model_copy(update={"current_phase": phase})}
    )
