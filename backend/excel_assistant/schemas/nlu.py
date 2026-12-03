"""Natural-language understanding contracts."""

from __future__ import annotations

from enum import StrEnum
from typing import Literal, Union

from pydantic import BaseModel, ConfigDict, Field, model_validator

from excel_assistant.enums import Decision, OutputMode

ScalarLiteral = str | int | float | bool | None


class Intent(StrEnum):
    """High-level goals the pipeline can recognise."""

    AGGREGATE = "aggregate"
    FILTER_ROWS = "filter_rows"
    SORT_ROWS = "sort_rows"
    FORMULA_WRITE = "formula_write"
    SCHEMA_QUERY = "schema_query"
    PROFILE = "profile"
    LOOKUP = "lookup"
    JOIN = "join"
    CREATE_CHART = "create_chart"
    PIVOT_SUMMARY = "pivot_summary"
    UNKNOWN = "unknown"


INTENT_PHASES: dict[Intent, int] = {
    Intent.AGGREGATE: 1,
    Intent.FILTER_ROWS: 1,
    Intent.SORT_ROWS: 1,
    Intent.FORMULA_WRITE: 1,
    Intent.SCHEMA_QUERY: 1,
    Intent.PROFILE: 1,
    Intent.UNKNOWN: 1,
    Intent.LOOKUP: 2,
    Intent.JOIN: 2,
    Intent.CREATE_CHART: 3,
    Intent.PIVOT_SUMMARY: 4,
}


def intent_phase(intent: Intent) -> int:
    """Delivery phase in which an intent becomes executable."""

    return INTENT_PHASES[intent]


class AggregateFunction(StrEnum):
    """Aggregates approved for Phase 1.

    MEDIAN and other statistical aggregates are intentionally absent: they are
    not in the approved Phase 1 capability list and must not be selectable
    before a phase explicitly enables them.
    """

    SUM = "sum"
    AVERAGE = "average"
    COUNT = "count"
    MIN = "min"
    MAX = "max"


class LookupMethod(StrEnum):
    """Exact-match lookup methods whose evidence Phase 2 can consume.

    This is deliberately an NLU-layer contract: the plan-layer ``LookupMode``
    remains the executable vocabulary and is mapped from this enum by the
    planner. Keeping the two separate avoids a schema import cycle.
    """

    VLOOKUP = "vlookup"
    XLOOKUP = "xlookup"
    INDEX_MATCH = "index_match"


class EntityKind(StrEnum):
    COLUMN = "column"
    SHEET = "sheet"
    RANGE = "range"
    VALUE = "value"
    FUNCTION = "function"
    DATE = "date"
    NUMBER = "number"
    CONDITION = "condition"
    UNKNOWN = "unknown"


class EntitySource(StrEnum):
    RULE = "rule"
    LEXICAL = "lexical"
    SEMANTIC = "semantic"


class ComparisonOperator(StrEnum):
    EQ = "eq"
    NEQ = "neq"
    GT = "gt"
    GTE = "gte"
    LT = "lt"
    LTE = "lte"
    BETWEEN = "between"
    IN = "in"
    NOT_IN = "not_in"
    CONTAINS = "contains"


class ReferenceKind(StrEnum):
    LITERAL = "literal"
    AGGREGATE = "aggregate"
    COLUMN = "column"


class SuperlativeKind(StrEnum):
    HIGHEST = "highest"
    LOWEST = "lowest"


class SortDirection(StrEnum):
    ASCENDING = "ascending"
    DESCENDING = "descending"


class NegationScope(StrEnum):
    """What a negation actually applies to.

    Keeping the scope explicit prevents "don't calculate the average",
    "excluding IT employees" and "employees not in IT" from collapsing into
    one ambiguous flag.
    """

    OPERATION = "operation"
    PREDICATE = "predicate"
    VALUE = "value"


class LogicalOperator(StrEnum):
    """How sibling predicates or condition groups combine."""

    AND = "and"
    OR = "or"


class ResolutionStage(StrEnum):
    EXACT = "exact"
    NORMALIZED = "normalized"
    ALIAS = "alias"
    FUZZY = "fuzzy"
    SEMANTIC = "semantic"


class NLULayer(StrEnum):
    RULES = "rules"
    SEMANTIC = "semantic"
    FUSED = "fused"


class DetectedEntity(BaseModel):
    """A span of user text identified as a candidate entity."""

    model_config = ConfigDict(frozen=True)

    kind: EntityKind
    raw_text: str = Field(min_length=1)
    value: ScalarLiteral = None
    confidence: float = Field(default=1.0, ge=0.0, le=1.0)
    source: EntitySource = EntitySource.RULE
    span_start: int | None = Field(default=None, ge=0)
    span_end: int | None = Field(default=None, ge=0)

    @model_validator(mode="after")
    def _check_span(self) -> "DetectedEntity":
        if (
            self.span_start is not None
            and self.span_end is not None
            and self.span_end < self.span_start
        ):
            raise ValueError("span_end must be greater than or equal to span_start")
        return self


class ComparisonSpec(BaseModel):
    """Relative or literal comparison attached to a request."""

    model_config = ConfigDict(frozen=True)

    operator: ComparisonOperator
    reference_kind: ReferenceKind
    literal_value: ScalarLiteral = None
    reference_aggregate: AggregateFunction | None = None
    upper_value: str | int | float | None = None

    @model_validator(mode="after")
    def _check_reference(self) -> "ComparisonSpec":
        if self.operator is ComparisonOperator.BETWEEN:
            if self.literal_value is None:
                raise ValueError("between comparisons require a lower value")
            if self.upper_value is None:
                raise ValueError("between comparisons require upper_value")
        if (
            self.reference_kind is ReferenceKind.AGGREGATE
            and self.reference_aggregate is None
        ):
            raise ValueError("aggregate comparisons require reference_aggregate")
        return self


class ModifierSpec(BaseModel):
    """Negation, superlative and comparison modifiers for one request."""

    model_config = ConfigDict(frozen=True)

    negated: bool = False
    negation_scope: NegationScope | None = None
    superlative: SuperlativeKind | None = None
    comparison: ComparisonSpec | None = None

    @model_validator(mode="after")
    def _check_negation(self) -> "ModifierSpec":
        if self.negated and self.negation_scope is None:
            raise ValueError("negated requests must declare a negation_scope")
        if not self.negated and self.negation_scope is not None:
            raise ValueError("negation_scope is only valid when negated is true")
        return self


class ConditionSpec(BaseModel):
    """One filter predicate extracted from the request.

    This is NLU evidence, not the executable plan: the field is still an
    un-resolved ``DetectedEntity`` and negation is preserved with its scope.
    The planner resolves the field and translates the predicate into a plan
    ``Condition``; it never has to re-read the user's sentence.

    Negation forms are deliberately kept distinct:

    * ``operator='neq'`` is a scalar not-equals predicate.
    * ``operator='not_in'`` is a membership exclusion.
    * a :class:`ConditionGroup` with ``negated=True`` is a negated compound or
      arbitrary predicate; it is never flattened into ``not_in``.
    """

    model_config = ConfigDict(frozen=True)

    kind: Literal["condition"] = "condition"
    field: DetectedEntity
    operator: ComparisonOperator
    value: ScalarLiteral = None
    upper_value: str | int | float | None = None
    values: tuple[ScalarLiteral, ...] = ()
    negated: bool = False
    negation_scope: NegationScope | None = None

    @model_validator(mode="after")
    def _check_condition(self) -> "ConditionSpec":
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

        if self.negated:
            if self.negation_scope is not NegationScope.PREDICATE:
                raise ValueError(
                    "leaf negation must use negation_scope='predicate'; "
                    "use operator 'neq' or 'not_in' for value-level negation"
                )
            if self.operator is not ComparisonOperator.BETWEEN:
                raise ValueError(
                    "leaf negation is only required for 'between'; encode "
                    "scalar and membership negation as 'neq'/'not_in' or use "
                    "a negated condition group"
                )
        elif self.negation_scope is not None:
            raise ValueError("negation_scope is only valid when negated is true")
        return self


class ConditionGroup(BaseModel):
    """A nested boolean expression over filter predicates.

    ``negated`` means the whole group is negated (``not (A and B)``); it is
    not the same as a ``not_in`` membership test or a scalar ``neq``. The
    planner is responsible for pushing the negation to the leaves when it
    builds the executable plan, but the original group shape is preserved in
    the NLU evidence.
    """

    model_config = ConfigDict(frozen=True)

    kind: Literal["group"] = "group"
    operator: LogicalOperator = LogicalOperator.AND
    conditions: tuple[Union[ConditionSpec, "ConditionGroup"], ...] = Field(
        min_length=1
    )
    negated: bool = False
    negation_scope: NegationScope | None = None

    @model_validator(mode="after")
    def _check_negation(self) -> "ConditionGroup":
        if self.negated and self.negation_scope is not NegationScope.PREDICATE:
            raise ValueError(
                "a negated condition group must use negation_scope='predicate'"
            )
        if not self.negated and self.negation_scope is not None:
            raise ValueError("negation_scope is only valid when negated is true")
        return self


ConditionGroup.model_rebuild()



class SortSpec(BaseModel):
    """One requested sort key, including direction and optional row limit.

    ``field`` is optional when the sort target is the result of an aggregate
    (for example "show the totals sorted descending"); the planner then uses
    the aggregate output as the key.
    """

    model_config = ConfigDict(frozen=True)

    field: DetectedEntity | None = None
    direction: SortDirection = SortDirection.ASCENDING
    limit: int | None = Field(default=None, ge=1)


class LookupSpec(BaseModel):
    """Structured lookup evidence for the planner.

    Fields remain unresolved :class:`DetectedEntity` values so the workbook
    resolver keeps sole authority over physical columns and sheets. A missing
    lookup value is represented by ``None``; an explicitly supplied empty
    string remains ``""`` and must not be collapsed into a missing value.
    """

    model_config = ConfigDict(frozen=True)

    mode: LookupMethod | None = None
    lookup_value: ScalarLiteral = None
    lookup_field: DetectedEntity | None = None
    return_field: DetectedEntity | None = None
    # ``sheet`` is the lookup source sheet. ``context_sheet`` is the optional
    # scan/output sheet when the lookup table lives elsewhere. Both stay
    # unresolved evidence; the planner alone binds them to workbook sheets.
    sheet: DetectedEntity | None = None
    context_sheet: DetectedEntity | None = None
    approximate: bool = False
    warnings: tuple[str, ...] = ()


class JoinKind(StrEnum):
    """Exact join types whose evidence Phase 2 can consume."""

    INNER = "inner"
    LEFT = "left"


class ChartKind(StrEnum):
    """Chart types the NLU layer can recognise.

    Current Phase 3 supports BAR, COLUMN, LINE, PIE, DOUGHNUT and AREA. SCATTER
    is retained so a request is recognised and rejected explicitly instead of
    being silently mapped to a supported chart; bubble requests are rejected by
    the parser in the same way.
    """

    BAR = "bar"
    COLUMN = "column"
    LINE = "line"
    PIE = "pie"
    SCATTER = "scatter"
    AREA = "area"
    DOUGHNUT = "doughnut"


class JoinProjectionSpec(BaseModel):
    """One explicitly projected field and its output alias.

    The field stays unresolved so the workbook resolver keeps sole authority
    over physical columns and sheets. The optional ``side`` hint records an
    explicit ``left.``/``right.`` qualifier without letting the NLU layer bind a
    worksheet itself.
    """

    model_config = ConfigDict(frozen=True)

    field: DetectedEntity
    alias: str = Field(min_length=1)
    side: Literal["left", "right"] | None = None


class JoinSpec(BaseModel):
    """Structured exact-join evidence for the planner.

    All sheet and field values remain unresolved :class:`DetectedEntity`
    values. A missing or unsafe parameter is withheld and reported in
    ``warnings``; it is never silently converted to a lookup or a different
    join type.
    """

    model_config = ConfigDict(frozen=True)

    how: JoinKind | None = None
    left_sheet: DetectedEntity | None = None
    right_sheet: DetectedEntity | None = None
    left_key: DetectedEntity | None = None
    right_key: DetectedEntity | None = None
    projections: tuple[JoinProjectionSpec, ...] = ()
    warnings: tuple[str, ...] = ()

    @model_validator(mode="after")
    def _check_alias_uniqueness(self) -> "JoinSpec":
        aliases = [item.alias.casefold() for item in self.projections]
        if len(aliases) != len(set(aliases)):
            raise ValueError("join projection aliases must be unique case-insensitively")
        return self


class ChartSpec(BaseModel):
    """Structured static-chart evidence for the planner.

    Every field reference stays an unresolved :class:`DetectedEntity`; only the
    workbook-aware planner binds it to a physical column. A missing or unsafe
    parameter is withheld and reported in ``warnings`` rather than guessed.
    """

    model_config = ConfigDict(frozen=True)

    chart_type: ChartKind | None = None
    category_field: DetectedEntity | None = None
    value_fields: tuple[DetectedEntity, ...] = ()
    title: str | None = Field(default=None, min_length=1, max_length=120)
    warnings: tuple[str, ...] = ()


class PivotValueSpec(BaseModel):
    """One requested pivot value and its explicit aggregate evidence.

    The field remains an unresolved :class:`DetectedEntity`; the aggregate is
    ``None`` unless the user stated it. No aggregate is inferred from field
    type, position or workbook contents.
    """

    model_config = ConfigDict(frozen=True)

    field: DetectedEntity
    function: AggregateFunction | None = None


class PivotTotalsSpec(BaseModel):
    """Explicit totals evidence; ``None`` means the user did not state it."""

    model_config = ConfigDict(frozen=True)

    rows: bool | None = None
    columns: bool | None = None
    grand: bool | None = None


class PivotSpec(BaseModel):
    """Structured static-pivot evidence for the planner.

    Every field reference stays an unresolved :class:`DetectedEntity`, and all
    filters reuse the validated condition contracts. Missing or unsafe evidence
    is withheld and reported in ``warnings``; the NLU layer never invents a
    field, aggregate, filter or output mode.
    """

    model_config = ConfigDict(frozen=True)

    rows: tuple[DetectedEntity, ...] = ()
    columns: tuple[DetectedEntity, ...] = ()
    values: tuple[PivotValueSpec, ...] = ()
    filters: tuple[ConditionSpec, ...] = ()
    totals: PivotTotalsSpec = Field(default_factory=PivotTotalsSpec)
    output_mode: OutputMode | None = None
    warnings: tuple[str, ...] = ()


class ProfileSpec(BaseModel):
    """Structured person/entity profile evidence for the planner.

    The target stays an unresolved literal: it is a *value* to search for, not
    a workbook column. The planner chooses a name-like scan column and encodes
    the profile as an executable ``contains`` predicate so the independent
    evaluator can search every worksheet for a partial, case-insensitive match.
    """

    model_config = ConfigDict(frozen=True)

    target: str = Field(min_length=1)
    warnings: tuple[str, ...] = ()


class CandidateMatch(BaseModel):
    """One candidate considered by the workbook-aware resolver."""

    model_config = ConfigDict(frozen=True)

    key: str = Field(min_length=1)
    qualified_name: str = Field(min_length=1)
    score: float = Field(ge=0.0, le=1.0)
    stage: ResolutionStage
    accepted: bool = False
    reason: str | None = None


class ResolutionTrace(BaseModel):
    """Evidence collected while resolving one entity."""

    model_config = ConfigDict(frozen=True)

    target_text: str = Field(min_length=1)
    selected_key: str | None = None
    stage: ResolutionStage | None = None
    candidates: tuple[CandidateMatch, ...] = ()
    ambiguity: bool = False
    notes: tuple[str, ...] = ()


class ResolvedEntity(BaseModel):
    """A detected entity anchored to a concrete workbook column."""

    model_config = ConfigDict(frozen=True)

    entity: DetectedEntity
    key: str = Field(min_length=1)
    sheet: str = Field(min_length=1)
    header_original: str
    qualified_name: str = Field(min_length=1)
    stage: ResolutionStage
    score: float = Field(ge=0.0, le=1.0)


class ConfidenceReport(BaseModel):
    """Five independent confidence dimensions plus the top-two gap.

    ``ambiguity`` uses 0.0 = unambiguous and 1.0 = fully ambiguous, so every
    dimension follows "higher is better" except this one, which the
    orchestrator reads as a penalty gate.
    """

    model_config = ConfigDict(frozen=True)

    intent: float = Field(ge=0.0, le=1.0)
    entity_resolution: float = Field(ge=0.0, le=1.0)
    schema_validity: float = Field(ge=0.0, le=1.0)
    required_parameters: float = Field(ge=0.0, le=1.0)
    ambiguity: float = Field(ge=0.0, le=1.0)
    intent_top_two_gap: float | None = Field(default=None, ge=0.0, le=1.0)
    notes: tuple[str, ...] = ()


class NLUResult(BaseModel):
    """Structured interpretation of one query.

    A simple conjunctive filter uses ``conditions``. A nested or negated
    compound filter uses ``condition_group`` instead; the two representations
    are mutually exclusive so the planner has exactly one source of truth.
    """

    model_config = ConfigDict(frozen=True)

    raw_query: str = Field(min_length=1)
    preprocessed_query: str | None = None
    intent: Intent
    aggregate_function: AggregateFunction | None = None
    entities: tuple[DetectedEntity, ...] = ()
    conditions: tuple[ConditionSpec, ...] = ()
    condition_group: ConditionGroup | None = None
    sorts: tuple[SortSpec, ...] = ()
    modifiers: ModifierSpec = Field(default_factory=ModifierSpec)
    profile: ProfileSpec | None = None
    lookup: LookupSpec | None = None
    join: JoinSpec | None = None
    chart: ChartSpec | None = None
    pivot: PivotSpec | None = None
    resolutions: tuple[ResolvedEntity, ...] = ()
    traces: tuple[ResolutionTrace, ...] = ()
    layer: NLULayer = NLULayer.RULES
    warnings: tuple[str, ...] = ()

    @model_validator(mode="after")
    def _check_condition_representation(self) -> "NLUResult":
        if self.condition_group is not None and self.conditions:
            raise ValueError(
                "use either flat conditions or a condition_group, not both"
            )
        return self


class NLUOutcome(BaseModel):
    """NLU result plus the confidence decision taken by the orchestrator."""

    model_config = ConfigDict(frozen=True)

    result: NLUResult
    confidence: ConfidenceReport
    decision: Decision
    reasons: tuple[str, ...] = ()
