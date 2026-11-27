"""Operation-plan (AST) contracts.

The complete node vocabulary for phases 1-4 is declared here so later phases
never require breaking changes. :func:`validate_phase` enforces that only the
node types enabled for the configured phase can execute; unsupported nodes
raise a typed :class:`~excel_assistant.errors.UnsupportedOperationError`
instead of being silently substituted.
"""

from __future__ import annotations

import hashlib
import json
from collections.abc import Sequence
from enum import StrEnum
from typing import Annotated, Literal, Union

from pydantic import BaseModel, ConfigDict, Field, computed_field, model_validator

from excel_assistant.enums import OutputMode
from excel_assistant.errors import UnsupportedOperationError
from excel_assistant.schemas.nlu import (
    AggregateFunction,
    ComparisonOperator,
    LogicalOperator,
)

LiteralValue = str | int | float | bool | None


def canonical_digest(value: object, *, ensure_ascii: bool = True) -> str:
    """SHA-256 of compact, key-sorted JSON.

    Defaults match ``content_hash`` for backward compatibility. Callers that
    need the same text as ``serialization.canonical_json`` pass
    ``ensure_ascii=False``. Stdlib-only so schema modules can fingerprint
    validated context without importing the planning layer.
    """

    canonical = json.dumps(
        value,
        sort_keys=True,
        separators=(",", ":"),
        ensure_ascii=ensure_ascii,
    )
    return hashlib.sha256(canonical.encode("utf-8")).hexdigest()


class NodeKind(StrEnum):
    SCAN = "scan"
    FILTER = "filter"
    AGGREGATE = "aggregate"
    SORT = "sort"
    EMIT = "emit"
    WRITE = "write"
    LOOKUP = "lookup"
    JOIN = "join"
    CHART = "chart"
    PIVOT = "pivot"


NODE_PHASE: dict[NodeKind, int] = {
    NodeKind.SCAN: 1,
    NodeKind.FILTER: 1,
    NodeKind.AGGREGATE: 1,
    NodeKind.SORT: 1,
    NodeKind.EMIT: 1,
    NodeKind.WRITE: 1,
    NodeKind.LOOKUP: 2,
    NodeKind.JOIN: 2,
    NodeKind.CHART: 3,
    NodeKind.PIVOT: 4,
}


LogicalCombine = LogicalOperator
"""Backwards-compatible plan-layer name for the shared operator enum."""


class EmitKind(StrEnum):
    VALUE = "value"
    TABLE = "table"
    FORMULA = "formula"


class WriteContent(StrEnum):
    FORMULA = "formula"
    VALUES = "values"


class LookupMode(StrEnum):
    VLOOKUP = "vlookup"
    XLOOKUP = "xlookup"
    INDEX_MATCH = "index_match"


class JoinHow(StrEnum):
    INNER = "inner"
    LEFT = "left"


class ChartType(StrEnum):
    BAR = "bar"
    COLUMN = "column"
    LINE = "line"
    PIE = "pie"
    SCATTER = "scatter"
    AREA = "area"
    DOUGHNUT = "doughnut"


class FieldRef(BaseModel):
    """A resolved column reference used by plan nodes."""

    model_config = ConfigDict(frozen=True)

    key: str = Field(min_length=1)
    sheet: str = Field(min_length=1)
    header: str = ""

    @computed_field  # type: ignore[prop-decorator]
    @property
    def qualified_name(self) -> str:
        return f"{self.sheet}.{self.header}" if self.header else self.key


class Condition(BaseModel):
    """A single predicate applied to a field.

    Scalar operators use ``value`` (``BETWEEN`` additionally uses
    ``upper_value``). Membership operators (``in`` / ``not_in``) use
    ``values`` so inclusion and negated membership are represented explicitly
    rather than being folded into equality. A scalar not-equals predicate is
    the distinct ``neq`` operator, never a negated ``eq``.
    """

    model_config = ConfigDict(frozen=True)

    kind: Literal["condition"] = "condition"
    field: FieldRef
    operator: ComparisonOperator
    value: LiteralValue = None
    upper_value: str | int | float | None = None
    values: tuple[LiteralValue, ...] = ()
    reference_node: str | None = None

    @model_validator(mode="after")
    def _check_operator_payload(self) -> "Condition":
        if self.operator is ComparisonOperator.BETWEEN:
            if self.value is None:
                raise ValueError("between conditions require a lower value")
            if self.upper_value is None:
                raise ValueError("between conditions require upper_value")
            if self.values:
                raise ValueError("between conditions do not use values")
        elif self.operator in (ComparisonOperator.IN, ComparisonOperator.NOT_IN):
            if not self.values:
                raise ValueError(
                    f"{self.operator.value} conditions require at least one value"
                )
            if self.value is not None:
                raise ValueError(
                    f"{self.operator.value} conditions use values, not value"
                )
            if self.upper_value is not None:
                raise ValueError(
                    f"{self.operator.value} conditions do not use upper_value"
                )
        elif self.values:
            raise ValueError(
                f"{self.operator.value} conditions do not use values; use value"
            )
        return self


class FilterGroup(BaseModel):
    """A nested boolean expression in an executable filter.

    ``negated`` is the executable form of a negated compound predicate. It is
    distinct from ``not_in`` membership and from the scalar ``neq`` operator.
    The planner is expected to have resolved leaf negation into the canonical
    operator before this node is validated.
    """

    model_config = ConfigDict(frozen=True)

    kind: Literal["group"] = "group"
    operator: LogicalCombine = LogicalCombine.AND
    conditions: tuple[Union[Condition, "FilterGroup"], ...] = Field(min_length=1)
    negated: bool = False


FilterGroup.model_rebuild()


class SortKey(BaseModel):
    model_config = ConfigDict(frozen=True)

    field: FieldRef
    ascending: bool = True


class ScanNode(BaseModel):
    model_config = ConfigDict(frozen=True)

    id: str = Field(min_length=1)
    node: Literal["scan"] = "scan"
    sheet: str = Field(min_length=1)
    cell_range: str | None = None


class FilterNode(BaseModel):
    model_config = ConfigDict(frozen=True)

    id: str = Field(min_length=1)
    node: Literal["filter"] = "filter"
    conditions: tuple[Condition, ...] = ()
    condition_tree: FilterGroup | None = None
    combine: LogicalCombine = LogicalCombine.AND

    @model_validator(mode="after")
    def _check_representation(self) -> "FilterNode":
        has_flat = bool(self.conditions)
        has_tree = self.condition_tree is not None
        if has_flat == has_tree:
            raise ValueError(
                "a filter node requires exactly one of conditions or condition_tree"
            )
        if has_tree and self.combine is not LogicalCombine.AND:
            raise ValueError(
                "combine is only used with flat conditions; set the operator on "
                "condition_tree instead"
            )
        return self


class AggregateNode(BaseModel):
    model_config = ConfigDict(frozen=True)

    id: str = Field(min_length=1)
    node: Literal["aggregate"] = "aggregate"
    function: AggregateFunction
    field: FieldRef | None = None
    output_alias: str | None = None

    @model_validator(mode="after")
    def _check_field(self) -> "AggregateNode":
        if self.function is not AggregateFunction.COUNT and self.field is None:
            raise ValueError(f"{self.function.value} requires a target field")
        return self


class SortNode(BaseModel):
    model_config = ConfigDict(frozen=True)

    id: str = Field(min_length=1)
    node: Literal["sort"] = "sort"
    keys: tuple[SortKey, ...] = Field(min_length=1)
    limit: int | None = Field(default=None, ge=1)


class EmitNode(BaseModel):
    model_config = ConfigDict(frozen=True)

    id: str = Field(min_length=1)
    node: Literal["emit"] = "emit"
    kind: EmitKind = EmitKind.VALUE
    source_node: str | None = None


class WriteNode(BaseModel):
    model_config = ConfigDict(frozen=True)

    id: str = Field(min_length=1)
    node: Literal["write"] = "write"
    target_sheet: str = Field(min_length=1)
    target_cell: str | None = None
    content: WriteContent = WriteContent.FORMULA
    source_node: str | None = None


class LookupNode(BaseModel):
    """Phase 2 contract."""

    model_config = ConfigDict(frozen=True)

    id: str = Field(min_length=1)
    node: Literal["lookup"] = "lookup"
    mode: LookupMode
    lookup_value: LiteralValue = None
    lookup_field: FieldRef
    return_field: FieldRef
    approximate: bool = False


class JoinProjection(BaseModel):
    """One projected join output column with a caller-visible alias."""

    model_config = ConfigDict(frozen=True)

    field: FieldRef
    alias: str = Field(min_length=1)
    side: Literal["left", "right"]


class JoinNode(BaseModel):
    """Phase 2 contract for exact, scalar-keyed cross-sheet joins.

    ``projections`` defaults to an empty tuple for AST-schema compatibility;
    the validation gate requires at least one explicit projection.
    """

    model_config = ConfigDict(frozen=True)

    id: str = Field(min_length=1)
    node: Literal["join"] = "join"
    left_sheet: str = Field(min_length=1)
    right_sheet: str = Field(min_length=1)
    left_key: FieldRef
    right_key: FieldRef
    how: JoinHow = JoinHow.INNER
    projections: tuple[JoinProjection, ...] = ()

    @model_validator(mode="after")
    def _check_aliases(self) -> "JoinNode":
        aliases = [item.alias.casefold() for item in self.projections]
        if len(aliases) != len(set(aliases)):
            raise ValueError("join projection aliases must be unique case-insensitively")
        return self


class ChartNode(BaseModel):
    """Phase 3 contract."""

    model_config = ConfigDict(frozen=True)

    id: str = Field(min_length=1)
    node: Literal["chart"] = "chart"
    chart_type: ChartType
    category_field: FieldRef | None = None
    value_fields: tuple[FieldRef, ...] = Field(min_length=1)
    title: str | None = None
    source_node: str | None = None


class PivotValue(BaseModel):
    model_config = ConfigDict(frozen=True)

    field: FieldRef
    function: AggregateFunction
    alias: str | None = None


class PivotTotals(BaseModel):
    model_config = ConfigDict(frozen=True)

    rows: bool = True
    columns: bool = False
    grand: bool = True


class PivotNode(BaseModel):
    """Phase 4 contract: static summary tables plus a PivotRecipe.

    Native Excel PivotTable objects are explicitly out of scope; the values in
    the generated summary are correct regardless of the artifact type.
    """

    model_config = ConfigDict(frozen=True)

    id: str = Field(min_length=1)
    node: Literal["pivot"] = "pivot"
    rows: tuple[FieldRef, ...] = Field(min_length=1)
    columns: tuple[FieldRef, ...] = ()
    values: tuple[PivotValue, ...] = Field(min_length=1)
    filters: tuple[Condition, ...] = ()
    totals: PivotTotals = Field(default_factory=PivotTotals)
    output_mode: OutputMode = OutputMode.SUMMARY_TABLE


PlanNode = Annotated[
    ScanNode
    | FilterNode
    | AggregateNode
    | SortNode
    | EmitNode
    | WriteNode
    | LookupNode
    | JoinNode
    | ChartNode
    | PivotNode,
    Field(discriminator="node"),
]


def ast_content_hash(
    nodes: Sequence[PlanNode],
    *,
    schema_version: int = 1,
) -> str:
    """Content hash of the final canonical AST, independent of query/provenance.

    The payload is intentionally identical to :meth:`OperationPlan.content_hash`
    so a plan's identity and its content hash cannot disagree.
    """

    payload = {
        "schema_version": schema_version,
        "nodes": [node.model_dump(mode="json") for node in nodes],
    }
    return canonical_digest(payload)


def plan_id_from_ast(
    nodes: Sequence[PlanNode],
    *,
    schema_version: int = 1,
) -> str:
    """Derive a content-addressed ``plan_id`` from the final AST.

    Scheme: ``plan-`` + the first 16 hex characters of :func:`ast_content_hash`.
    The query, intent, workbook identity and phase never contribute to the id;
    the full 64-character content hash remains available via ``content_hash``.
    """

    return f"plan-{ast_content_hash(nodes, schema_version=schema_version)[:16]}"


def _condition_references(expression: Condition | FilterGroup) -> list[str]:
    if isinstance(expression, Condition):
        return [expression.reference_node] if expression.reference_node else []
    references: list[str] = []
    for child in expression.conditions:
        references.extend(_condition_references(child))
    return references


class OperationPlan(BaseModel):
    """Validated, versioned execution plan. The single source of truth."""

    model_config = ConfigDict(frozen=True)

    schema_version: int = 1
    plan_id: str = Field(min_length=1)
    query: str = ""
    nodes: tuple[PlanNode, ...] = Field(min_length=1)

    @classmethod
    def from_nodes(
        cls,
        nodes: Sequence[PlanNode],
        *,
        query: str = "",
        schema_version: int = 1,
    ) -> "OperationPlan":
        """Build a plan whose ``plan_id`` is derived from its final AST."""

        node_tuple = tuple(nodes)
        return cls(
            schema_version=schema_version,
            plan_id=plan_id_from_ast(node_tuple, schema_version=schema_version),
            query=query,
            nodes=node_tuple,  # type: ignore[arg-type]
        )

    @model_validator(mode="after")
    def _check_references(self) -> "OperationPlan":
        ids = [node.id for node in self.nodes]
        if len(ids) != len(set(ids)):
            raise ValueError("plan node ids must be unique")
        known = set(ids)
        for node in self.nodes:
            references: list[str] = []
            source = getattr(node, "source_node", None)
            if source:
                references.append(source)
            for condition in getattr(node, "conditions", ()):
                references.extend(_condition_references(condition))
            for condition in getattr(node, "filters", ()):
                references.extend(_condition_references(condition))
            tree = getattr(node, "condition_tree", None)
            if tree is not None:
                references.extend(_condition_references(tree))
            for reference in references:
                if reference not in known:
                    raise ValueError(
                        f"node {node.id!r} references unknown node {reference!r}"
                    )
        return self

    def node(self, node_id: str) -> PlanNode | None:
        for node in self.nodes:
            if node.id == node_id:
                return node
        return None

    def node_kinds(self) -> tuple[NodeKind, ...]:
        return tuple(NodeKind(node.node) for node in self.nodes)

    def required_phase(self) -> int:
        return max(NODE_PHASE[NodeKind(node.node)] for node in self.nodes)

    def content_hash(self) -> str:
        """Deterministic hash of the executable AST (used by the audit trail).

        Excludes ``plan_id``, ``query`` and workbook metadata. New planners use
        the same payload for ``plan_id`` via :func:`ast_content_hash`.
        """

        return ast_content_hash(self.nodes, schema_version=self.schema_version)


def validate_phase(plan: OperationPlan, current_phase: int) -> None:
    """Raise when the plan needs a later phase than the one configured."""

    for node in plan.nodes:
        required = NODE_PHASE[NodeKind(node.node)]
        if required > current_phase:
            raise UnsupportedOperationError(
                operation=node.node,
                required_phase=required,
                current_phase=current_phase,
            )
