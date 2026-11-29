"""Independent validation gate for executable operation plans.

Validation is deliberately destructive-free: it inspects a plan, never mutates
it, and never substitutes a different field, operator, value or node. A failed
check raises :class:`~excel_assistant.errors.PlanningError` with a stable
``details['reason']``.
"""

from __future__ import annotations

from collections.abc import Iterator, Mapping, Sequence
from datetime import datetime

from pydantic import BaseModel

from excel_assistant.config import AppConfig
from excel_assistant.enums import OutputMode
from excel_assistant.errors import UnsupportedOperationError
from excel_assistant.planning.a1 import parse_a1_cell, parse_a1_range
from excel_assistant.planning.errors import planning_error
from excel_assistant.planning.types import (
    check_literal,
    check_operator,
    comparable_column_type,
    is_finite_number,
    parse_iso_date_literal,
)
from excel_assistant.schemas.nlu import AggregateFunction, ComparisonOperator
from excel_assistant.schemas.plan import (
    NODE_PHASE,
    AggregateNode,
    ChartNode,
    ChartType,
    Condition,
    EmitKind,
    EmitNode,
    FieldRef,
    FilterGroup,
    FilterNode,
    JoinHow,
    JoinNode,
    LookupMode,
    LookupNode,
    NodeKind,
    OperationPlan,
    PivotNode,
    ScanNode,
    SortNode,
    WriteContent,
    WriteNode,
    plan_id_from_ast,
    validate_phase,
)
from excel_assistant.schemas.planning import (
    PlanRejectionReason,
    ValidatedPlan,
    _issue_validated_plan,
)
from excel_assistant.schemas.workbook import ColumnType, WorkbookSchema

_SUPPORTED_SCHEMA_VERSIONS = frozenset({1})
# Checkpoint 2 unlocks exact scalar lookups, Checkpoint B unlocks exact table
# joins, Phase 3 admits chart nodes, and Phase 4 admits strict static pivot
# nodes. Phase availability is enforced by ``validate_phase`` and the pivot's
# own validator; no node kind is permanently outside the capability ladder.
_PHASE_3_CHART_TYPES = frozenset(
    {
        ChartType.BAR,
        ChartType.COLUMN,
        ChartType.LINE,
        ChartType.PIE,
        ChartType.DOUGHNUT,
        ChartType.AREA,
    }
)
_SINGLE_VALUE_CHART_TYPES = frozenset(
    {ChartType.PIE, ChartType.DOUGHNUT}
)
_APPROVED_PIVOT_AGGREGATES = frozenset(
    {
        AggregateFunction.SUM,
        AggregateFunction.COUNT,
        AggregateFunction.AVERAGE,
        AggregateFunction.MIN,
        AggregateFunction.MAX,
    }
)
_ORDERED_OPERATORS = frozenset(
    {
        ComparisonOperator.GT,
        ComparisonOperator.GTE,
        ComparisonOperator.LT,
        ComparisonOperator.LTE,
    }
)

# Source capabilities mirror the independent evaluator: scan, filter, aggregate
# and sort nodes all retain a frame, while only an aggregate also retains a
# scalar. A sort therefore cannot feed a VALUE or FORMULA emit. Checkpoint 2
# adds lookup as a Phase 2-only scalar VALUE source; it never feeds a formula
# because formula generation/evaluation remain Phase 1 capabilities.
_TABLE_SOURCE_TYPES = (ScanNode, FilterNode, AggregateNode, SortNode)
_SCALAR_SOURCE_TYPES = (AggregateNode,)
_LOOKUP_VALUE_SOURCE_TYPES = (LookupNode,)
_JOIN_TABLE_SOURCE_TYPES = (JoinNode,)
_EMIT_SOURCE_TYPES = {
    EmitKind.VALUE: _SCALAR_SOURCE_TYPES + _LOOKUP_VALUE_SOURCE_TYPES,
    EmitKind.TABLE: _TABLE_SOURCE_TYPES + _JOIN_TABLE_SOURCE_TYPES,
    EmitKind.FORMULA: _SCALAR_SOURCE_TYPES,
}


def _invalid(message: str, **details: object) -> Exception:
    return planning_error(PlanRejectionReason.INVALID_PLAN, message, **details)


def _walk_models(value: object) -> Iterator[BaseModel]:
    """Yield nested Pydantic models without touching computed fields."""

    if isinstance(value, BaseModel):
        yield value
        for field_name in type(value).model_fields:
            yield from _walk_models(getattr(value, field_name))
    elif isinstance(value, (tuple, list, set, frozenset)):
        for item in value:
            yield from _walk_models(item)
    elif isinstance(value, Mapping):
        for item in value.values():
            yield from _walk_models(item)


def _field_refs(node: BaseModel) -> Iterator[FieldRef]:
    for model in _walk_models(node):
        if isinstance(model, FieldRef):
            yield model


def _condition_refs(node: BaseModel) -> Iterator[str]:
    for model in _walk_models(node):
        if isinstance(model, Condition) and model.reference_node is not None:
            yield model.reference_node


def _check_field_scope(nodes: Sequence[BaseModel], scan_sheet: str) -> None:
    """Reject fields outside each node's permitted worksheet scope.

    Ordinary nodes remain restricted to the single scanned worksheet. A
    ``LookupNode`` may reference its bound lookup source sheet; a ``JoinNode``
    may reference both of its explicitly bound worksheets.
    """

    for node in nodes:
        allowed = {scan_sheet}
        if isinstance(node, LookupNode):
            allowed.update({node.lookup_field.sheet, node.return_field.sheet})
        elif isinstance(node, JoinNode):
            allowed.update({node.left_sheet, node.right_sheet})
        for field in _field_refs(node):
            if field.sheet not in allowed:
                raise _invalid(
                    f"field {field.key!r} declares sheet {field.sheet!r}, which "
                    f"is outside the permitted scope of node {node.id!r}",
                    node=node.id,
                    field=field.key,
                    expected_sheet=scan_sheet,
                    actual_sheet=field.sheet,
                    allowed_sheets=sorted(allowed, key=str.casefold),
                )


def _check_reachability(
    nodes: Sequence[BaseModel],
    terminal: BaseModel,
) -> None:
    """Reject nodes that cannot influence the terminal node.

    A node without an explicit ``source_node`` feeds the next node in the
    linear chain; condition ``reference_node`` edges are dependencies as well.
    """

    known = {node.id for node in nodes}
    positions = {node.id: index for index, node in enumerate(nodes)}
    edges: dict[str, tuple[str, ...]] = {}
    for index, node in enumerate(nodes):
        producers: list[str] = []
        if not isinstance(node, ScanNode):
            source = getattr(node, "source_node", None)
            if source is not None:
                producers.append(source)
            elif index > 0:
                producers.append(nodes[index - 1].id)
        producers.extend(_condition_refs(node))
        unique_producers = tuple(dict.fromkeys(producers))
        edges[node.id] = unique_producers
        for producer in unique_producers:
            if producer not in known:
                raise _invalid(
                    f"node {node.id!r} references unknown node {producer!r}",
                    node=node.id,
                    source=producer,
                )
            if positions[producer] >= index:
                raise _invalid(
                    f"node {node.id!r} references {producer!r}, which is not an "
                    "earlier node",
                    node=node.id,
                    source=producer,
                )

    reachable: set[str] = set()
    stack = [terminal.id]
    while stack:
        current = stack.pop()
        if current in reachable:
            continue
        reachable.add(current)
        stack.extend(edges.get(current, ()))

    orphans = [node.id for node in nodes if node.id not in reachable]
    if orphans:
        raise _invalid(
            f"node(s) {', '.join(orphans)} are not reachable from terminal "
            f"{terminal.id!r}",
            node=orphans[0],
            terminal=terminal.id,
            orphan_nodes=orphans,
        )


def _between_order_key(value: object, column_type: ColumnType) -> object:
    if column_type is ColumnType.NUMERIC:
        return float(value)  # type: ignore[arg-type]
    if column_type is ColumnType.DATE:
        parsed = parse_iso_date_literal(str(value))
        if parsed is None:
            raise _invalid(f"invalid date literal {value!r} in between condition")
        if isinstance(parsed, datetime):
            return parsed
        return datetime.combine(parsed, datetime.min.time())
    return value


def _check_between_order(
    condition: Condition,
    column_type: ColumnType,
    *,
    node_id: str,
) -> None:
    lower = _between_order_key(condition.value, column_type)
    upper = _between_order_key(condition.upper_value, column_type)
    try:
        inverted = lower > upper
    except TypeError as exc:  # pragma: no cover - guarded by check_literal
        raise _invalid(
            f"between bounds in node {node_id!r} are not comparable",
            node=node_id,
        ) from exc
    if inverted:
        raise planning_error(
            PlanRejectionReason.INVALID_VALUE,
            f"between condition in node {node_id!r} has inverted bounds",
            node=node_id,
            field=condition.field.key,
            lower=repr(condition.value),
            upper=repr(condition.upper_value),
        )


def _column_for(
    field: FieldRef,
    schema: WorkbookSchema,
    *,
    node_id: str,
) -> tuple[object, object]:
    column = schema.column_by_key(field.key)
    if column is None:
        raise _invalid(
            f"node {node_id!r} references unknown field {field.key!r}",
            node=node_id,
            field=field.key,
        )
    if column.sheet != field.sheet:
        raise _invalid(
            f"field {field.key!r} declares sheet {field.sheet!r} but the "
            f"workbook has {column.sheet!r}",
            node=node_id,
            field=field.key,
            expected_sheet=column.sheet,
            actual_sheet=field.sheet,
        )
    if field.header and field.header != column.header_original:
        raise _invalid(
            f"field {field.key!r} header {field.header!r} does not match "
            f"workbook header {column.header_original!r}",
            node=node_id,
            field=field.key,
        )
    return column, getattr(column, "data_type")


def _check_field_usable(
    field: FieldRef,
    schema: WorkbookSchema,
    *,
    node_id: str,
) -> object:
    column, column_type = _column_for(field, schema, node_id=node_id)
    if not comparable_column_type(column_type):
        raise planning_error(
            PlanRejectionReason.INVALID_FIELD_TYPE,
            f"field {field.key!r} has unusable type {column_type.value}",
            node=node_id,
            field=field.key,
            column_type=column_type.value,
        )
    return column


def _check_lookup_literal(
    value: object,
    column_type: ColumnType,
    *,
    node_id: str,
    field_name: str,
) -> None:
    """Check an exact-match literal against the resolved key type."""

    if column_type is ColumnType.NUMERIC:
        valid = is_finite_number(value)
    elif column_type is ColumnType.TEXT:
        valid = isinstance(value, str)
    elif column_type is ColumnType.DATE:
        valid = isinstance(value, str) and parse_iso_date_literal(value) is not None
    elif column_type is ColumnType.BOOLEAN:
        valid = isinstance(value, bool)
    else:  # pragma: no cover - guarded by comparable_column_type
        valid = False
    if not valid:
        raise planning_error(
            PlanRejectionReason.INVALID_VALUE,
            f"lookup value {value!r} is not valid for a "
            f"{getattr(column_type, 'value', column_type)} lookup field",
            node=node_id,
            field=field_name,
            column_type=getattr(column_type, "value", column_type),
            value=repr(value),
        )


def _check_chart_shape(nodes: Sequence[BaseModel]) -> None:
    """Require the exact Phase 3 ``Scan -> Chart`` terminal shape."""

    charts = [node for node in nodes if isinstance(node, ChartNode)]
    if not charts:
        return
    if len(charts) != 1:
        raise _invalid(
            f"a chart plan has exactly one chart node, got {len(charts)}",
            chart_node_count=len(charts),
        )

    forbidden = tuple(
        node.id
        for node in nodes
        if not isinstance(node, (ScanNode, ChartNode))
    )
    if forbidden:
        raise _invalid(
            "chart plans admit only one scan node and one chart node; "
            f"found unsupported nodes: {', '.join(forbidden)}",
            node=forbidden[0],
            forbidden_nodes=forbidden,
        )

    chart = charts[0]
    if nodes[-1] is not chart:
        raise _invalid(
            "a chart node must be the terminal node of its plan",
            node=chart.id,
        )
    scan = nodes[0]
    if not isinstance(scan, ScanNode) or chart.source_node != scan.id:
        raise _invalid(
            f"chart node {chart.id!r} must source the plan's scan node",
            node=chart.id,
            source_node=chart.source_node,
            scan_node=getattr(scan, "id", None),
        )


def _check_chart_node(
    node: ChartNode,
    schema: WorkbookSchema,
    *,
    scan_sheet: str,
) -> None:
    """Validate one Phase 3 chart node without repairing its payload."""

    if node.chart_type not in _PHASE_3_CHART_TYPES:
        raise planning_error(
            PlanRejectionReason.INVALID_VALUE,
            f"chart type {node.chart_type.value!r} is not supported in Phase 3",
            node=node.id,
            chart_type=node.chart_type.value,
            supported=sorted(kind.value for kind in _PHASE_3_CHART_TYPES),
        )
    if node.category_field is None:
        raise planning_error(
            PlanRejectionReason.MISSING_PARAMETER,
            f"chart node {node.id!r} requires exactly one category field",
            node=node.id,
        )
    if not node.value_fields:
        raise planning_error(
            PlanRejectionReason.MISSING_PARAMETER,
            f"chart node {node.id!r} requires at least one value field",
            node=node.id,
        )
    if (
        node.chart_type in _SINGLE_VALUE_CHART_TYPES
        and len(node.value_fields) != 1
    ):
        raise planning_error(
            PlanRejectionReason.INVALID_VALUE,
            f"{node.chart_type.value} chart node {node.id!r} requires exactly "
            f"one value field, got {len(node.value_fields)}",
            node=node.id,
            chart_type=node.chart_type.value,
            value_field_count=len(node.value_fields),
        )

    keys = [field.key for field in node.value_fields]
    if len(set(keys)) != len(keys):
        raise planning_error(
            PlanRejectionReason.AMBIGUOUS_FIELD,
            f"chart node {node.id!r} has duplicate value fields",
            node=node.id,
            value_fields=keys,
        )
    if node.category_field.key in keys:
        raise planning_error(
            PlanRejectionReason.INVALID_PLAN,
            f"chart node {node.id!r} cannot reuse its category as a value field",
            node=node.id,
            field=node.category_field.key,
        )

    for field in (node.category_field, *node.value_fields):
        column = _check_field_usable(field, schema, node_id=node.id)
        if getattr(column, "sheet", None) != scan_sheet:
            raise planning_error(
                PlanRejectionReason.INVALID_PLAN,
                f"chart field {field.key!r} must belong to the scanned sheet",
                node=node.id,
                field=field.key,
                scan_sheet=scan_sheet,
            )
    for field in node.value_fields:
        column = schema.column_by_key(field.key)
        if column is None or getattr(column, "data_type") is not ColumnType.NUMERIC:
            actual = None if column is None else getattr(column, "data_type").value
            raise planning_error(
                PlanRejectionReason.INVALID_FIELD_TYPE,
                f"chart value field {field.key!r} must be numeric, got {actual}",
                node=node.id,
                field=field.key,
                column_type=actual,
            )


def _check_pivot_shape(nodes: Sequence[BaseModel]) -> None:
    """Require the exact Phase 4 ``Scan -> Pivot`` terminal shape."""

    pivots = [node for node in nodes if isinstance(node, PivotNode)]
    if not pivots:
        return
    if len(pivots) != 1:
        raise _invalid(
            f"a pivot plan has exactly one pivot node, got {len(pivots)}",
            pivot_node_count=len(pivots),
        )
    if len(nodes) != 2:
        raise _invalid(
            "a pivot plan admits exactly one scan node and one pivot node; "
            f"got {len(nodes)} nodes",
            node_count=len(nodes),
        )
    scan, pivot = nodes
    if not isinstance(scan, ScanNode):
        raise _invalid("a pivot plan must start with a scan node")
    if nodes[-1] is not pivot:
        raise _invalid(
            "a pivot node must be the terminal node of its plan",
            node=pivot.id,
        )


def _check_pivot_node(
    node: PivotNode,
    config: AppConfig,
    schema: WorkbookSchema,
    *,
    scan_sheet: str,
) -> None:
    """Validate a Phase 4 static pivot node without repairing its payload."""

    if config.phase.current_phase < 4:
        raise planning_error(
            PlanRejectionReason.PHASE_GATED,
            f"pivot node {node.id!r} requires phase 4; current phase is "
            f"{config.phase.current_phase}",
            node=node.id,
            required_phase=4,
            current_phase=config.phase.current_phase,
        )
    if node.output_mode is OutputMode.RECIPE_ONLY:
        raise planning_error(
            PlanRejectionReason.INVALID_VALUE,
            "recipe-only pivot output is not supported; only summary_table "
            "output is available",
            node=node.id,
            output_mode=node.output_mode.value,
        )
    if node.output_mode is not OutputMode.SUMMARY_TABLE:
        raise planning_error(
            PlanRejectionReason.INVALID_VALUE,
            f"pivot output mode {node.output_mode!r} is not supported",
            node=node.id,
            output_mode=str(node.output_mode),
        )
    if not node.rows:
        raise planning_error(
            PlanRejectionReason.MISSING_PARAMETER,
            f"pivot node {node.id!r} requires at least one row field",
            node=node.id,
            parameter="rows",
        )
    if not node.values:
        raise planning_error(
            PlanRejectionReason.MISSING_PARAMETER,
            f"pivot node {node.id!r} requires at least one value field",
            node=node.id,
            parameter="values",
        )

    structural_fields = [
        *node.rows,
        *node.columns,
        *(condition.field for condition in node.filters),
    ]
    fields = [
        *structural_fields,
        *(item.field for item in node.values),
    ]
    structural_keys = [field.key for field in structural_fields]
    duplicates = sorted(
        {key for key in structural_keys if structural_keys.count(key) > 1}
    )
    if duplicates:
        raise planning_error(
            PlanRejectionReason.AMBIGUOUS_FIELD,
            f"pivot node {node.id!r} reuses a field in row, column or filter roles",
            node=node.id,
            duplicate_fields=duplicates,
        )
    assignments = [
        f"{item.field.key}:{item.function.value}" for item in node.values
    ]
    duplicate_assignments = sorted(
        {item for item in assignments if assignments.count(item) > 1}
    )
    if duplicate_assignments:
        raise planning_error(
            PlanRejectionReason.AMBIGUOUS_FIELD,
            f"pivot node {node.id!r} repeats the same value aggregate",
            node=node.id,
            duplicate_assignments=duplicate_assignments,
        )
    aliases = [item.alias for item in node.values if item.alias is not None]
    folded = [alias.casefold() for alias in aliases]
    if len(folded) != len(set(folded)):
        raise planning_error(
            PlanRejectionReason.AMBIGUOUS_FIELD,
            f"pivot node {node.id!r} has duplicate value aliases",
            node=node.id,
            aliases=aliases,
        )

    for field in fields:
        column = _check_field_usable(field, schema, node_id=node.id)
        if getattr(column, "sheet") != scan_sheet:
            raise planning_error(
                PlanRejectionReason.INVALID_PLAN,
                f"pivot field {field.key!r} must belong to the scanned sheet",
                node=node.id,
                field=field.key,
                scan_sheet=scan_sheet,
            )

    for item in node.values:
        if item.function not in _APPROVED_PIVOT_AGGREGATES:
            raise planning_error(
                PlanRejectionReason.INVALID_OPERATOR,
                f"pivot aggregate {item.function.value!r} is not approved",
                node=node.id,
                aggregate=item.function.value,
            )
        if item.function is AggregateFunction.COUNT:
            continue
        column = schema.column_by_key(item.field.key)
        if column is None or getattr(column, "data_type") is not ColumnType.NUMERIC:
            actual = None if column is None else getattr(column, "data_type").value
            raise planning_error(
                PlanRejectionReason.INVALID_FIELD_TYPE,
                f"pivot aggregate {item.function.value!r} requires a numeric "
                f"field, got {actual}",
                node=node.id,
                field=item.field.key,
                column_type=actual,
            )

    for condition in node.filters:
        if condition.reference_node is not None:
            raise _invalid(
                f"pivot filter in node {node.id!r} cannot reference an aggregate",
                node=node.id,
                field=condition.field.key,
            )
        _check_condition(
            condition,
            schema,
            node_id=node.id,
            earlier_nodes={},
        )

    for label, enabled in (
        ("rows", node.totals.rows),
        ("columns", node.totals.columns),
        ("grand", node.totals.grand),
    ):
        if not isinstance(enabled, bool):
            raise _invalid(
                f"pivot totals {label!r} must be an explicit boolean",
                node=node.id,
                totals=label,
            )


def _check_lookup_shape(nodes: Sequence[BaseModel]) -> None:
    """Require the exact ``Scan -> Lookup -> Emit(VALUE)`` scalar shape."""

    lookup_nodes = [node for node in nodes if isinstance(node, LookupNode)]
    if not lookup_nodes:
        return
    if len(lookup_nodes) != 1:
        raise _invalid(
            f"a lookup plan has exactly one lookup node, got {len(lookup_nodes)}",
            lookup_node_count=len(lookup_nodes),
        )

    forbidden = tuple(
        node.id
        for node in nodes
        if isinstance(node, (FilterNode, SortNode, AggregateNode, WriteNode))
    )
    if forbidden:
        raise _invalid(
            f"lookup plans cannot include filter, sort, aggregate or write "
            f"nodes: {', '.join(forbidden)}",
            node=forbidden[0],
            forbidden_nodes=forbidden,
        )

    emits = [node for node in nodes if isinstance(node, EmitNode)]
    if len(emits) != 1 or emits[0].kind is not EmitKind.VALUE:
        raise _invalid(
            "a lookup plan has exactly one value emit node",
            emit_count=len(emits),
            emit_kinds=[node.kind.value for node in emits],
        )

    lookup = lookup_nodes[0]
    emit = emits[0]
    emit_index = next(index for index, node in enumerate(nodes) if node is emit)
    previous_id = nodes[emit_index - 1].id if emit_index > 0 else None
    source_id = emit.source_node or previous_id
    if source_id != lookup.id:
        raise _invalid(
            f"lookup value emit {emit.id!r} must source lookup node "
            f"{lookup.id!r}",
            node=emit.id,
            source=source_id,
            lookup=lookup.id,
        )
    if nodes[-1] is not emit:
        raise _invalid(
            "a lookup plan ends with its single value emit node",
            node=emit.id,
        )


def _check_lookup_node(
    node: LookupNode,
    schema: WorkbookSchema,
    *,
    scan_sheet: str,
) -> None:
    """Validate one exact scalar lookup node without repairing its payload."""

    if node.mode not in set(LookupMode):
        raise planning_error(
            PlanRejectionReason.INVALID_VALUE,
            f"lookup mode {node.mode!r} is not supported",
            node=node.id,
            lookup_mode=str(node.mode),
        )
    if node.approximate:
        raise planning_error(
            PlanRejectionReason.INVALID_VALUE,
            f"lookup node {node.id!r} requires approximate matching",
            node=node.id,
            parameter="approximate",
            value=True,
        )
    if node.lookup_value is None:
        raise planning_error(
            PlanRejectionReason.MISSING_PARAMETER,
            f"lookup node {node.id!r} has no lookup value",
            node=node.id,
            parameter="lookup_value",
        )

    lookup_column, lookup_type = _column_for(
        node.lookup_field, schema, node_id=node.id
    )
    return_column, return_type = _column_for(
        node.return_field, schema, node_id=node.id
    )
    if not comparable_column_type(lookup_type):
        raise planning_error(
            PlanRejectionReason.INVALID_FIELD_TYPE,
            f"lookup field {node.lookup_field.key!r} has unusable type "
            f"{getattr(lookup_type, 'value', lookup_type)}",
            node=node.id,
            field=node.lookup_field.key,
        )
    if not comparable_column_type(return_type):
        raise planning_error(
            PlanRejectionReason.INVALID_FIELD_TYPE,
            f"return field {node.return_field.key!r} has unusable type "
            f"{getattr(return_type, 'value', return_type)}",
            node=node.id,
            field=node.return_field.key,
        )
    source_sheets = {
        node.lookup_field.sheet,
        node.return_field.sheet,
        getattr(lookup_column, "sheet"),
        getattr(return_column, "sheet"),
    }
    if len(source_sheets) != 1:
        raise _invalid(
            f"lookup node {node.id!r} must read both fields from one lookup "
            "source worksheet",
            node=node.id,
            sheets=sorted(source_sheets, key=str.casefold),
            scan_sheet=scan_sheet,
        )

    _check_lookup_literal(
        node.lookup_value,
        lookup_type,
        node_id=node.id,
        field_name=node.lookup_field.key,
    )
    if (
        node.mode is LookupMode.VLOOKUP
        and getattr(return_column, "index") < getattr(lookup_column, "index")
    ):
        raise planning_error(
            PlanRejectionReason.INVALID_VALUE,
            f"lookup node {node.id!r} uses VLOOKUP with a return column to "
            "the left of the lookup column",
            node=node.id,
            lookup_field=node.lookup_field.key,
            return_field=node.return_field.key,
            lookup_mode=node.mode.value,
        )


def _check_join_shape(nodes: Sequence[BaseModel]) -> None:
    """Require the exact ``Scan -> Join -> Emit(TABLE)`` shape."""

    join_nodes = [node for node in nodes if isinstance(node, JoinNode)]
    if not join_nodes:
        return
    if len(join_nodes) != 1:
        raise _invalid(
            f"a join plan has exactly one join node, got {len(join_nodes)}",
            join_node_count=len(join_nodes),
        )
    if any(isinstance(node, LookupNode) for node in nodes):
        raise _invalid(
            "join plans cannot include lookup nodes",
            join=join_nodes[0].id,
        )
    forbidden = tuple(
        node.id
        for node in nodes
        if isinstance(node, (FilterNode, SortNode, AggregateNode, WriteNode))
    )
    if forbidden:
        raise _invalid(
            f"join plans cannot include filter, sort, aggregate or write "
            f"nodes: {', '.join(forbidden)}",
            node=forbidden[0],
            forbidden_nodes=forbidden,
        )

    emits = [node for node in nodes if isinstance(node, EmitNode)]
    if len(emits) != 1 or emits[0].kind is not EmitKind.TABLE:
        raise _invalid(
            "a join plan has exactly one table emit node",
            emit_count=len(emits),
            emit_kinds=[node.kind.value for node in emits],
        )

    join = join_nodes[0]
    emit = emits[0]
    emit_index = next(index for index, node in enumerate(nodes) if node is emit)
    source_id = emit.source_node or (
        nodes[emit_index - 1].id if emit_index > 0 else None
    )
    if source_id != join.id or nodes.index(join) != emit_index - 1:
        raise _invalid(
            f"join table emit {emit.id!r} must source join node {join.id!r} "
            "as the immediately preceding node",
            node=emit.id,
            source=source_id,
            join=join.id,
        )
    if nodes[-1] is not emit:
        raise _invalid(
            "a join plan ends with its single table emit node",
            node=emit.id,
        )


def _check_join_node(
    node: JoinNode,
    schema: WorkbookSchema,
    *,
    scan_sheet: str,
) -> None:
    """Validate one exact join node without repairing or coercing its payload."""

    if node.how not in set(JoinHow):
        raise planning_error(
            PlanRejectionReason.INVALID_VALUE,
            f"join mode {node.how!r} is not supported",
            node=node.id,
            join_how=str(node.how),
        )
    if node.left_sheet != scan_sheet:
        raise _invalid(
            f"join node {node.id!r} left sheet {node.left_sheet!r} must match "
            f"the scan sheet {scan_sheet!r}",
            node=node.id,
            left_sheet=node.left_sheet,
            scan_sheet=scan_sheet,
        )
    if schema.sheet(node.right_sheet) is None:
        raise planning_error(
            PlanRejectionReason.UNRESOLVED_FIELD,
            f"join node {node.id!r} references unknown sheet "
            f"{node.right_sheet!r}",
            node=node.id,
            sheet=node.right_sheet,
        )
    if node.left_sheet.casefold() == node.right_sheet.casefold():
        raise _invalid(
            f"join node {node.id!r} requires two distinct worksheets",
            node=node.id,
            left_sheet=node.left_sheet,
            right_sheet=node.right_sheet,
        )

    if node.left_key.sheet != node.left_sheet:
        raise _invalid(
            f"join node {node.id!r} left key is outside the left worksheet",
            node=node.id,
            field=node.left_key.key,
            sheet=node.left_key.sheet,
        )
    if node.right_key.sheet != node.right_sheet:
        raise _invalid(
            f"join node {node.id!r} right key is outside the right worksheet",
            node=node.id,
            field=node.right_key.key,
            sheet=node.right_key.sheet,
        )
    key_types: list[object] = []
    for field in (node.left_key, node.right_key):
        _, column_type = _column_for(field, schema, node_id=node.id)
        if not comparable_column_type(column_type):
            raise planning_error(
                PlanRejectionReason.INVALID_FIELD_TYPE,
                f"join key {field.key!r} has unusable type "
                f"{getattr(column_type, 'value', column_type)}",
                node=node.id,
                field=field.key,
            )
        key_types.append(column_type)
    if key_types[0] != key_types[1]:
        raise planning_error(
            PlanRejectionReason.INVALID_FIELD_TYPE,
            f"join node {node.id!r} keys have different workbook types; "
            "exact matching never coerces between types",
            node=node.id,
            left_key=node.left_key.key,
            right_key=node.right_key.key,
            left_type=getattr(key_types[0], "value", key_types[0]),
            right_type=getattr(key_types[1], "value", key_types[1]),
        )

    if not node.projections:
        raise planning_error(
            PlanRejectionReason.MISSING_PARAMETER,
            f"join node {node.id!r} requires explicit projected fields",
            node=node.id,
            parameter="projections",
        )
    aliases = [item.alias.casefold() for item in node.projections]
    if len(aliases) != len(set(aliases)):
        raise planning_error(
            PlanRejectionReason.AMBIGUOUS_FIELD,
            f"join node {node.id!r} has duplicate projection aliases",
            node=node.id,
            aliases=aliases,
        )
    for projection in node.projections:
        expected_sheet = (
            node.left_sheet if projection.side == "left" else node.right_sheet
        )
        if projection.field.sheet != expected_sheet:
            raise _invalid(
                f"projection {projection.alias!r} declares sheet "
                f"{projection.field.sheet!r} but its side is {projection.side!r}",
                node=node.id,
                alias=projection.alias,
                expected_sheet=expected_sheet,
                actual_sheet=projection.field.sheet,
            )
        _, column_type = _column_for(projection.field, schema, node_id=node.id)
        if not comparable_column_type(column_type):
            raise planning_error(
                PlanRejectionReason.INVALID_FIELD_TYPE,
                f"projection field {projection.field.key!r} has unusable type "
                f"{getattr(column_type, 'value', column_type)}",
                node=node.id,
                field=projection.field.key,
            )


def _check_condition_payload(
    condition: Condition,
    column_type: ColumnType,
    *,
    node_id: str,
    earlier_nodes: Mapping[str, object],
) -> None:
    operator = condition.operator
    if condition.reference_node is not None:
        if condition.reference_node not in earlier_nodes:
            raise _invalid(
                f"condition in node {node_id!r} references "
                f"{condition.reference_node!r}, which is not an earlier node",
                node=node_id,
                reference=condition.reference_node,
            )
        if not isinstance(earlier_nodes[condition.reference_node], AggregateNode):
            raise _invalid(
                f"condition in node {node_id!r} references "
                f"{condition.reference_node!r}, which is not an aggregate node",
                node=node_id,
                reference=condition.reference_node,
            )
        if operator not in _ORDERED_OPERATORS:
            raise planning_error(
                PlanRejectionReason.INVALID_OPERATOR,
                f"operator {operator.value!r} cannot compare against an "
                "aggregate output",
                node=node_id,
                operator=operator.value,
            )
        if column_type is not ColumnType.NUMERIC:
            raise planning_error(
                PlanRejectionReason.INVALID_FIELD_TYPE,
                f"field {condition.field.key!r} has type {column_type.value}; "
                "an aggregate output can only be compared with a numeric field",
                node=node_id,
                field=condition.field.key,
                column_type=column_type.value,
            )
        if condition.value is not None or condition.values or condition.upper_value is not None:
            raise _invalid(
                f"aggregate comparison in node {node_id!r} must not carry a "
                "literal value",
                node=node_id,
            )
        return

    check_operator(operator, column_type, field_name=condition.field.key)
    if operator is ComparisonOperator.BETWEEN:
        if condition.value is None or condition.upper_value is None:
            raise _invalid(
                f"between condition in node {node_id!r} needs both bounds",
                node=node_id,
            )
        if condition.values:
            raise _invalid(
                f"between condition in node {node_id!r} cannot use values",
                node=node_id,
            )
        check_literal(
            condition.value,
            column_type,
            field_name=condition.field.key,
            operator=operator,
        )
        check_literal(
            condition.upper_value,
            column_type,
            field_name=condition.field.key,
            operator=operator,
        )
        _check_between_order(condition, column_type, node_id=node_id)
        return

    if operator in (ComparisonOperator.IN, ComparisonOperator.NOT_IN):
        if not isinstance(condition.values, tuple) or not condition.values:
            raise _invalid(
                f"{operator.value} condition in node {node_id!r} needs values",
                node=node_id,
            )
        if condition.value is not None or condition.upper_value is not None:
            raise _invalid(
                f"{operator.value} condition in node {node_id!r} cannot use "
                "scalar value fields",
                node=node_id,
            )
        for value in condition.values:
            check_literal(
                value,
                column_type,
                field_name=condition.field.key,
                operator=operator,
            )
        return

    if condition.value is None:
        raise _invalid(
            f"{operator.value} condition in node {node_id!r} has no value",
            node=node_id,
        )
    if condition.values or condition.upper_value is not None:
        raise _invalid(
            f"{operator.value} condition in node {node_id!r} has unexpected "
            "value payload",
            node=node_id,
        )
    check_literal(
        condition.value,
        column_type,
        field_name=condition.field.key,
        operator=operator,
    )


def _check_condition(
    expression: Condition | FilterGroup,
    schema: WorkbookSchema,
    *,
    node_id: str,
    earlier_nodes: Mapping[str, object],
) -> None:
    if isinstance(expression, Condition):
        _check_field_usable(expression.field, schema, node_id=node_id)
        _, column_type = _column_for(expression.field, schema, node_id=node_id)
        _check_condition_payload(
            expression,
            column_type,
            node_id=node_id,
            earlier_nodes=earlier_nodes,
        )
        return
    if not expression.conditions:
        raise _invalid(f"empty condition group in node {node_id!r}", node=node_id)
    for child in expression.conditions:
        _check_condition(
            child,
            schema,
            node_id=node_id,
            earlier_nodes=earlier_nodes,
        )


def _check_target_cell(value: str | None, *, node_id: str) -> str:
    if value is None:
        raise _invalid(f"write node {node_id!r} has no target cell", node=node_id)
    return parse_a1_cell(value, node_id=node_id)


def validate_plan(
    plan: OperationPlan,
    config: AppConfig,
    schema: WorkbookSchema,
) -> ValidatedPlan:
    """Validate an AST and issue the opaque execution hand-off token.

    The wrapped AST is returned unchanged on success. No normalisation,
    omission or repair is performed on failure. The token binds the validated
    config/schema context; only successful validation can create one.
    """

    if not isinstance(plan, OperationPlan):
        raise _invalid(
            "validate_plan requires an already-constructed OperationPlan; "
            "raw dicts and other objects are never coerced or repaired",
            expected_type="OperationPlan",
            actual_type=type(plan).__name__,
        )

    if plan.schema_version not in _SUPPORTED_SCHEMA_VERSIONS:
        raise _invalid(
            f"unsupported AST schema version {plan.schema_version}",
            schema_version=plan.schema_version,
            supported=sorted(_SUPPORTED_SCHEMA_VERSIONS),
        )

    expected_plan_id = plan_id_from_ast(
        plan.nodes, schema_version=plan.schema_version
    )
    if plan.plan_id != expected_plan_id:
        raise _invalid(
            "plan_id does not match the content-addressed AST",
            plan_id=plan.plan_id,
            expected_plan_id=expected_plan_id,
        )

    try:
        validate_phase(plan, config.phase.current_phase)
    except UnsupportedOperationError as exc:
        raise planning_error(
            PlanRejectionReason.PHASE_GATED,
            exc.message,
            **exc.details,
        ) from exc

    if config.confidence.schema_validity_required and not schema.is_reliable:
        raise planning_error(
            PlanRejectionReason.UNRELIABLE_SCHEMA,
            "workbook schema is not reliable; no AST may be approved from it",
            workbook_id=schema.workbook_id,
        )

    nodes = plan.nodes
    if not nodes or not isinstance(nodes[0], ScanNode):
        raise _invalid("a valid plan starts with a scan node")
    if sum(isinstance(node, ScanNode) for node in nodes) != 1:
        raise _invalid("a valid plan has exactly one scan node")
    if schema.sheet(nodes[0].sheet) is None:
        raise planning_error(
            PlanRejectionReason.UNRESOLVED_FIELD,
            f"scan sheet {nodes[0].sheet!r} does not exist in this workbook",
            sheet=nodes[0].sheet,
        )

    _check_chart_shape(nodes)
    _check_lookup_shape(nodes)
    _check_join_shape(nodes)
    _check_pivot_shape(nodes)

    if isinstance(nodes[-1], EmitNode) and nodes[-1].kind is EmitKind.FORMULA:
        raise _invalid("a formula emit must be followed by a write node")

    seen: set[str] = set()
    earlier: dict[str, object] = {}
    terminal_count = 0
    previous_id: str | None = None
    for node in nodes:
        if node.id in seen:
            raise _invalid(f"duplicate node id {node.id!r}", node=node.id)
        seen.add(node.id)
        kind = NodeKind(node.node)

        source = getattr(node, "source_node", None)
        if source is not None and source not in earlier:
            raise _invalid(
                f"node {node.id!r} references {source!r} before it is defined",
                node=node.id,
                source=source,
            )

        if isinstance(node, ScanNode):
            if node.cell_range is not None:
                parse_a1_range(node.cell_range, node_id=node.id)
        elif isinstance(node, FilterNode):
            if node.condition_tree is not None:
                _check_condition(
                    node.condition_tree,
                    schema,
                    node_id=node.id,
                    earlier_nodes=earlier,
                )
            for condition in node.conditions:
                _check_condition(
                    condition,
                    schema,
                    node_id=node.id,
                    earlier_nodes=earlier,
                )
        elif isinstance(node, ChartNode):
            _check_chart_node(node, schema, scan_sheet=nodes[0].sheet)
        elif isinstance(node, PivotNode):
            _check_pivot_node(
                node, config, schema, scan_sheet=nodes[0].sheet
            )
        elif isinstance(node, LookupNode):
            _check_lookup_node(node, schema, scan_sheet=nodes[0].sheet)
        elif isinstance(node, JoinNode):
            _check_join_node(node, schema, scan_sheet=nodes[0].sheet)
        elif isinstance(node, AggregateNode):
            if node.function.value not in {"sum", "average", "count", "min", "max"}:
                raise planning_error(
                    PlanRejectionReason.INVALID_OPERATOR,
                    f"aggregate {node.function.value!r} is not approved for Phase 1",
                    aggregate=node.function.value,
                )
            if node.function.value != "count":
                if node.field is None:
                    raise _invalid(
                        f"aggregate node {node.id!r} has no target field",
                        node=node.id,
                    )
                column = _check_field_usable(node.field, schema, node_id=node.id)
                if getattr(column, "data_type") is not ColumnType.NUMERIC:
                    raise planning_error(
                        PlanRejectionReason.INVALID_FIELD_TYPE,
                        f"aggregate {node.function.value!r} requires a numeric "
                        f"field, got {getattr(column, 'data_type').value}",
                        node=node.id,
                        field=node.field.key,
                        aggregate=node.function.value,
                    )
            elif node.field is not None:
                _check_field_usable(node.field, schema, node_id=node.id)
        elif isinstance(node, SortNode):
            for key in node.keys:
                _check_field_usable(key.field, schema, node_id=node.id)
            if node.limit is not None and node.limit < 1:
                raise _invalid(
                    f"sort node {node.id!r} has a non-positive limit",
                    node=node.id,
                    limit=node.limit,
                )
        elif isinstance(node, EmitNode):
            source_id = node.source_node or previous_id
            if source_id is not None and source_id not in earlier:
                raise _invalid(
                    f"emit node {node.id!r} references an unknown source",
                    node=node.id,
                    source=source_id,
                )
            if source_id is not None:
                source_node = earlier[source_id]
                allowed = _EMIT_SOURCE_TYPES.get(node.kind)
                if allowed is None:
                    raise _invalid(
                        f"emit node {node.id!r} has an unsupported emit kind "
                        f"{node.kind.value!r}",
                        node=node.id,
                        emit_kind=node.kind.value,
                    )
                if not isinstance(source_node, allowed):
                    source_kind = str(
                        getattr(source_node, "node", type(source_node).__name__)
                    )
                    raise _invalid(
                        f"emit node {node.id!r} of kind {node.kind.value!r} "
                        f"cannot source {source_kind!r} node {source_id!r}; the "
                        "source produces the wrong result kind",
                        node=node.id,
                        source=source_id,
                        source_kind=source_kind,
                        emit_kind=node.kind.value,
                    )
        elif isinstance(node, WriteNode):
            if node.content is not WriteContent.FORMULA:
                raise _invalid(
                    f"write node {node.id!r} content {node.content.value!r} is "
                    "not planned in Step 6",
                    node=node.id,
                )
            if schema.sheet(node.target_sheet) is None:
                raise planning_error(
                    PlanRejectionReason.UNRESOLVED_FIELD,
                    f"write target sheet {node.target_sheet!r} does not exist",
                    node=node.id,
                    sheet=node.target_sheet,
                )
            _check_target_cell(node.target_cell, node_id=node.id)
            if node.source_node is None:
                raise _invalid(
                    f"write node {node.id!r} has no source node",
                    node=node.id,
                )
        else:  # pragma: no cover - future phase nodes are rejected above
            raise _invalid(f"unknown node type {kind.value!r}", node=node.id)

        if isinstance(node, (WriteNode, ChartNode, PivotNode)) or (
            isinstance(node, EmitNode) and node.kind is not EmitKind.FORMULA
        ):
            terminal_count += 1
        earlier[node.id] = node
        previous_id = node.id

    if terminal_count != 1:
        raise _invalid(
            "a valid plan has exactly one terminal emit, write, chart or pivot node"
        )
    if not isinstance(nodes[-1], (EmitNode, WriteNode, ChartNode, PivotNode)):
        raise _invalid("a valid plan ends with an emit, write, chart or pivot node")

    terminal = nodes[-1]
    if isinstance(terminal, (ChartNode, PivotNode)):
        pass
    elif isinstance(terminal, WriteNode):
        source = plan.node(str(terminal.source_node))
        if not isinstance(source, EmitNode) or source.kind is not EmitKind.FORMULA:
            raise _invalid(
                "a formula write must be sourced from a formula emit node",
                node=terminal.id,
            )
    elif terminal.kind is EmitKind.FORMULA:
        raise _invalid("a formula emit must be followed by a write node")

    _check_field_scope(nodes, nodes[0].sheet)
    _check_reachability(nodes, terminal)

    return _issue_validated_plan(plan, config=config, schema=schema)


def validation_reasons(error: Exception) -> tuple[str, ...]:
    """Stable, human-readable reasons from a validation failure."""

    details: Mapping[str, object]
    if hasattr(error, "details") and isinstance(getattr(error, "details"), Mapping):
        details = getattr(error, "details")
        reason = str(details.get("reason", PlanRejectionReason.INVALID_PLAN.value))
    else:
        details = {}
        reason = PlanRejectionReason.INVALID_PLAN.value
    message = getattr(error, "message", str(error))
    return (f"{reason}: {message}",)


__all__ = ["is_finite_number", "validate_plan", "validation_reasons"]
