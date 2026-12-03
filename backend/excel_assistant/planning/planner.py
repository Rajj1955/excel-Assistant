"""Pure NLU-to-plan translation (Step 6).

The planner is a transformation:

``ConfidenceDecision + WorkbookSchema + AppConfig -> PlanningOutcome``

It consumes evidence that already exists in the decision's ``NLUResult``. It
never re-reads the natural-language query, never opens or writes a workbook,
never generates a formula string and never imports the execution layer.
"""

from __future__ import annotations

import re
from collections.abc import Callable
from typing import Final

from pydantic import ValidationError

from excel_assistant.config import AppConfig, load_config
from excel_assistant.enums import Decision, OutputMode
from excel_assistant.errors import PlanningError
from excel_assistant.normalization import normalize_header
from excel_assistant.planning.errors import (
    planning_error,
    take_traces,
    validation_error,
    with_traces,
)
from excel_assistant.planning.resolution import FieldResolver, _entity_text
from excel_assistant.planning.translation import translate_condition, translate_group
from excel_assistant.planning.types import (
    comparable_column_type,
    is_finite_number,
    parse_iso_date_literal,
)
from excel_assistant.planning.validation import validate_plan
from excel_assistant.planning.value_binding import bind_value_evidence
from excel_assistant.schemas.confidence import (
    ConfidenceDecision,
    ConfidenceSource,
    _waived_confirmation_warning,
)
from excel_assistant.schemas.nlu import (
    AggregateFunction,
    ChartKind,
    ComparisonOperator,
    ConditionGroup,
    ConditionSpec,
    DetectedEntity,
    EntityKind,
    Intent,
    JoinKind,
    PivotSpec,
    JoinProjectionSpec,
    JoinSpec,
    LookupSpec,
    NLUResult,
    ResolutionTrace,
    SortDirection,
    intent_phase,
)
from excel_assistant.schemas.plan import (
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
    JoinProjection,
    LogicalCombine,
    LookupMode,
    LookupNode,
    OperationPlan,
    PivotNode,
    PivotTotals,
    PivotValue,
    ScanNode,
    plan_id_from_ast,
    SortKey,
    SortNode,
    WriteContent,
    WriteNode,
)
from excel_assistant.schemas.planning import (
    PlanRejectionReason,
    PlanStatus,
    PlanningOutcome,
)
from excel_assistant.schemas.workbook import ColumnMeta, ColumnType, WorkbookSchema

_LOOKUP_WARNING_PREFIXES: Final[tuple[str, ...]] = (
    "ambiguous-lookup-evidence:",
    "missing-lookup-method:",
    "missing-lookup-value:",
    "missing-lookup-key:",
    "missing-lookup-return-field:",
    "unsupported-lookup-value:",
    "unsupported-lookup-approximate:",
)
_JOIN_WARNING_PREFIXES: Final[tuple[str, ...]] = (
    "ambiguous-join-evidence:",
    "missing-join-type:",
    "missing-join-left-sheet:",
    "missing-join-right-sheet:",
    "missing-join-left-key:",
    "missing-join-right-key:",
    "missing-join-projection:",
    "unsupported-join-evidence:",
)
_CHART_WARNING_PREFIXES: Final[tuple[str, ...]] = (
    "ambiguous-chart-evidence:",
    "missing-chart-type:",
    "unsupported-chart-type:",
    "missing-chart-category:",
    "missing-chart-value:",
)
_PIVOT_WARNING_PREFIXES: Final[tuple[str, ...]] = (
    "ambiguous-pivot-evidence:",
    "missing-pivot-row:",
    "missing-pivot-value:",
    "unsupported-pivot-output-mode:",
    "unsupported-pivot-aggregate:",
)
# Multiple explicit value aggregates are valid in a pivot. The Phase 1
# single-function warnings are therefore handled by the pivot builder instead
# of blocking the plan before it is built.
_PIVOT_DEFERRED_PREFIXES: Final[tuple[str, ...]] = (
    *_PIVOT_WARNING_PREFIXES,
    "multiple-aggregate-functions:",
    "unsupported-aggregate:",
)
_SUPPORTED_CHART_TYPES: Final[frozenset[ChartKind]] = frozenset(
    {
        ChartKind.BAR,
        ChartKind.COLUMN,
        ChartKind.LINE,
        ChartKind.PIE,
        ChartKind.DOUGHNUT,
        ChartKind.AREA,
    }
)
_SINGLE_VALUE_CHART_TYPES: Final[frozenset[ChartKind]] = frozenset(
    {ChartKind.PIE, ChartKind.DOUGHNUT}
)
_BLOCKING_PREFIXES: Final[tuple[str, ...]] = (
    "unresolved-filter-field:",
    "missing-value-filter:",
    "multiple-aggregate-functions:",
    "operation-negated:",
    "intent-not-recognized:",
    "unsupported-aggregate:",
    "intent-ambiguity:",
    "ambiguous-exclusion-field:",
    "aggregate-comparison:",
    "negation-without-predicate:",
    # Checkpoint 1 lookup and Checkpoint B join evidence are advisory to
    # Phase 1, but the Phase 2 planner maps each warning to a typed rejection.
    *_LOOKUP_WARNING_PREFIXES,
    *_JOIN_WARNING_PREFIXES,
    *_CHART_WARNING_PREFIXES,
)
_SUPPORTED_INTENTS: Final[frozenset[Intent]] = frozenset(
    {
        Intent.AGGREGATE,
        Intent.FILTER_ROWS,
        Intent.SORT_ROWS,
        Intent.FORMULA_WRITE,
        Intent.SCHEMA_QUERY,
        Intent.PROFILE,
        Intent.LOOKUP,
        Intent.JOIN,
        Intent.CREATE_CHART,
        Intent.PIVOT_SUMMARY,
    }
)
_CELL_RE: Final[re.Pattern[str]] = re.compile(
    r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$"
)

#: Header tokens that denote a person/entity name column. Used only to choose
#: the workbook column a profile's ``contains`` predicate is bound to; the
#: evaluator still searches every worksheet for the target.
_PROFILE_NAME_TOKENS: Final[frozenset[str]] = frozenset(
    {
        "name",
        "person",
        "people",
        "employee",
        "customer",
        "client",
        "contact",
        "salesperson",
        "member",
        "user",
        "owner",
        "author",
        "manager",
        "staff",
    }
)


def _profile_column(schema: WorkbookSchema) -> ColumnMeta | None:
    """Choose the text column a profile predicate is expressed against.

    Preference order is deterministic: the first text column whose normalized
    header contains a name token, then the first text column, then ``None``.
    A profile never invents a column and never rejects merely because the user
    did not name one.
    """

    text_columns = [
        column
        for column in schema.iter_columns()
        if column.data_type is ColumnType.TEXT
    ]
    for column in text_columns:
        header = column.header_normalized or normalize_header(
            column.header_original or column.key
        )
        if _PROFILE_NAME_TOKENS.intersection(header.split()):
            return column
    return text_columns[0] if text_columns else None



def _first_blocker(warnings: tuple[str, ...]) -> str | None:
    for warning in warnings:
        if warning.startswith(_BLOCKING_PREFIXES):
            return warning
    return None


def _lookup_rejection_reason(warning: str) -> PlanRejectionReason:
    """Map a Checkpoint 1 lookup warning to its plan-layer rejection reason."""

    if warning.startswith("ambiguous-lookup-evidence:"):
        return PlanRejectionReason.AMBIGUOUS_FIELD
    if warning.startswith("unsupported-lookup-value:") or warning.startswith(
        "unsupported-lookup-approximate:"
    ):
        return PlanRejectionReason.INVALID_VALUE
    return PlanRejectionReason.MISSING_PARAMETER


def _join_rejection_reason(warning: str) -> PlanRejectionReason:
    """Map Checkpoint B join evidence to a precise plan rejection reason."""

    if warning.startswith("ambiguous-join-evidence:"):
        return PlanRejectionReason.AMBIGUOUS_FIELD
    if warning.startswith("unsupported-join-evidence:"):
        return PlanRejectionReason.INVALID_VALUE
    return PlanRejectionReason.MISSING_PARAMETER


def _chart_rejection_reason(warning: str) -> PlanRejectionReason:
    """Map Phase 3 chart evidence to a precise plan rejection reason."""

    if warning.startswith("ambiguous-chart-evidence:"):
        return PlanRejectionReason.AMBIGUOUS_FIELD
    if warning.startswith("unsupported-chart-type:"):
        return PlanRejectionReason.INVALID_VALUE
    return PlanRejectionReason.MISSING_PARAMETER


def _pivot_rejection_reason(warning: str) -> PlanRejectionReason:
    """Map Phase 4 pivot evidence to a precise plan rejection reason."""

    if warning.startswith("ambiguous-pivot-evidence:"):
        return PlanRejectionReason.AMBIGUOUS_FIELD
    if warning.startswith(
        ("unsupported-pivot-output-mode:", "unsupported-pivot-aggregate:")
    ):
        return PlanRejectionReason.INVALID_VALUE
    return PlanRejectionReason.MISSING_PARAMETER


def _warning_key(entity: DetectedEntity) -> tuple[object, ...]:
    return (
        entity.kind,
        _entity_text(entity).casefold(),
        entity.span_start,
        entity.span_end,
    )


def _condition_fields(result: NLUResult) -> tuple[DetectedEntity, ...]:
    found: list[DetectedEntity] = []

    def visit(expression: ConditionSpec | ConditionGroup) -> None:
        if isinstance(expression, ConditionSpec):
            found.append(expression.field)
            return
        for child in expression.conditions:
            visit(child)

    for condition in result.conditions:
        visit(condition)
    if result.condition_group is not None:
        visit(result.condition_group)
    return tuple(found)


class OperationPlanner:
    """Build and validate a deterministic operation plan."""

    def __init__(self, config: AppConfig | None = None) -> None:
        self.config = config or load_config()

    def plan(
        self,
        decision: ConfidenceDecision,
        schema: WorkbookSchema,
    ) -> PlanningOutcome:
        """Return a planned outcome or a typed, evidence-preserving rejection."""

        result = decision.result
        warnings = tuple(result.warnings)
        waived_warning = _waived_confirmation_warning(decision)
        # Traces are request-local: never read from planner state or a previous
        # planning attempt.
        traces: tuple[ResolutionTrace, ...] = ()

        if decision.decision is not Decision.PROCEED:
            return self._reject(
                PlanRejectionReason.DECISION_NOT_PROCEED,
                f"confidence decision is {decision.decision.value}, not proceed",
                warnings=warnings,
                traces=traces,
                schema=schema,
                decision=decision.decision.value,
            )

        if decision.source is not ConfidenceSource.RULES or decision.model_prediction is not None:
            return self._reject(
                PlanRejectionReason.SEMANTIC_ORIGIN,
                "only a rules-originated decision can authorize a plan; "
                "semantic predictions are advisory",
                warnings=warnings,
                traces=traces,
                schema=schema,
                source=decision.source.value,
            )

        # Lookup and join warnings are handled inside their Phase 2 builders so
        # each one produces a specific typed rejection. At Phase 1, intent phase
        # gating still runs first, so this narrow exception cannot authorise
        # execution.
        deferred_prefixes: tuple[str, ...] = ()
        if result.intent is Intent.LOOKUP:
            deferred_prefixes = _LOOKUP_WARNING_PREFIXES
        elif result.intent is Intent.JOIN:
            deferred_prefixes = _JOIN_WARNING_PREFIXES
        elif result.intent is Intent.CREATE_CHART:
            deferred_prefixes = _CHART_WARNING_PREFIXES
        elif result.pivot is not None:
            deferred_prefixes = _PIVOT_DEFERRED_PREFIXES
        planning_warnings = (
            tuple(
                warning
                for warning in warnings
                if not warning.startswith(deferred_prefixes)
            )
            if deferred_prefixes
            else warnings
        )
        # A confirmed decision waives exactly one warning identity. The warning
        # remains in outcome evidence; it is only removed from blocker
        # consideration, so unrelated blockers stay fatal.
        blocker_candidates = planning_warnings
        if waived_warning is not None:
            blocker_candidates = tuple(
                warning
                for warning in planning_warnings
                if warning != waived_warning
            )
        blocker = _first_blocker(blocker_candidates)
        if blocker is not None or decision.conflicts:
            detail = blocker or "; ".join(decision.conflicts)
            return self._reject(
                PlanRejectionReason.BLOCKED_EVIDENCE,
                f"Step 3/5 evidence blocks planning: {detail}",
                warnings=warnings,
                traces=traces,
                schema=schema,
                evidence=detail,
            )

        try:
            built, traces = self._build_plan(decision, schema)
            validated = validate_plan(built, self.config, schema)
        except ValidationError as exc:
            converted = validation_error(exc)
            return self._reject(
                PlanRejectionReason.INVALID_PLAN,
                converted.message,
                warnings=warnings,
                traces=traces,
                schema=schema,
                **{
                    key: value
                    for key, value in converted.details.items()
                    if key != "reason"
                },
            )
        except PlanningError as exc:
            # A build failure may have recorded traces before raising; a
            # validation failure reuses the traces returned by the build.
            carried = tuple(
                item
                for item in take_traces(exc)
                if isinstance(item, ResolutionTrace)
            )
            if carried:
                traces = carried
            reason_value = str(exc.details.get("reason", PlanRejectionReason.INVALID_PLAN.value))
            try:
                reason = PlanRejectionReason(reason_value)
            except ValueError:
                reason = PlanRejectionReason.INVALID_PLAN
            return self._reject(
                reason,
                exc.message,
                warnings=warnings,
                traces=traces,
                schema=schema,
                **{key: value for key, value in exc.details.items() if key != "reason"},
            )

        return PlanningOutcome(
            status=PlanStatus.PLANNED,
            plan=validated,
            warnings=warnings,
            traces=traces,
            workbook_hash=schema.workbook_hash,
        )

    def _reject(
        self,
        reason: PlanRejectionReason,
        message: str,
        *,
        warnings: tuple[str, ...],
        traces: tuple[ResolutionTrace, ...],
        schema: WorkbookSchema,
        **details: object,
    ) -> PlanningOutcome:
        return PlanningOutcome(
            status=PlanStatus.REJECTED,
            rejection=reason,
            reasons=self._reason_pair(reason, message),
            warnings=warnings,
            traces=traces,
            details=details,
            workbook_hash=schema.workbook_hash,
        )

    @staticmethod
    def _reason_pair(reason: PlanRejectionReason, message: str) -> tuple[str, ...]:
        return (f"{reason.value}: {message}",)

    def _build_plan(
        self,
        decision: ConfidenceDecision,
        schema: WorkbookSchema,
    ) -> tuple[OperationPlan, tuple[ResolutionTrace, ...]]:
        result = decision.result
        intent = result.intent
        required_phase = intent_phase(intent)
        if required_phase > self.config.phase.current_phase:
            raise planning_error(
                PlanRejectionReason.PHASE_GATED,
                f"intent {intent.value!r} requires phase {required_phase}; "
                f"current phase is {self.config.phase.current_phase}",
                intent=intent.value,
                required_phase=required_phase,
                current_phase=self.config.phase.current_phase,
            )
        if intent not in _SUPPORTED_INTENTS:
            raise planning_error(
                PlanRejectionReason.UNSUPPORTED_INTENT,
                f"intent {intent.value!r} has no Phase 1 planner",
                intent=intent.value,
            )

        if intent is Intent.LOOKUP:
            return self._build_lookup_plan(decision, schema)
        if intent is Intent.JOIN:
            return self._build_join_plan(decision, schema)
        if intent is Intent.CREATE_CHART:
            return self._build_chart_plan(decision, schema)
        if intent is Intent.PIVOT_SUMMARY:
            return self._build_pivot_plan(decision, schema)

        if intent is Intent.PROFILE:
            return self._build_profile_plan(decision, schema)

        sheet_hint = self._sheet_hint(result, schema)
        resolver = FieldResolver(
            self.config,
            schema,
            preferred_sheet=sheet_hint,
            resolutions=result.resolutions,
        )
        all_traces: tuple[ResolutionTrace, ...] = ()
        try:
            cache: dict[DetectedEntity, FieldRef] = {}

            def resolve(entity: DetectedEntity) -> FieldRef:
                if entity not in cache:
                    cache[entity] = resolver.resolve(entity)
                return cache[entity]

            used_fields = list(_condition_fields(result))
            used_fields.extend(
                sort.field for sort in result.sorts if sort.field is not None
            )
            used_keys = {_warning_key(entity) for entity in used_fields}
            all_traces = resolver.traces

            # Explicit fields are resolved first because they determine the
            # worksheet scope for any value-only evidence Step 3 preserved.
            aggregate_field = self._aggregate_field(result, used_keys, resolve)
            sort_keys, sort_limit = self._sort_keys(result, resolve)
            sheet = sheet_hint or self._infer_sheet(cache, schema)

            binding = bind_value_evidence(result, schema, preferred_sheet=sheet)
            final_resolver = (
                FieldResolver(
                    self.config,
                    schema,
                    preferred_sheet=sheet,
                    resolutions=result.resolutions + binding.resolutions,
                )
                if binding.conditions
                else resolver
            )
            all_traces = all_traces + binding.traces
            filter_parts: list[object] = [self._filter_expression(result, final_resolver)]
            filter_parts.extend(
                translate_condition(condition, final_resolver)
                for condition in binding.conditions
            )
            all_traces = all_traces + final_resolver.traces
            present_parts = [part for part in filter_parts if part is not None]
            filter_expression: object | None = None
            if len(present_parts) == 1:
                filter_expression = present_parts[0]
            elif present_parts:
                filter_expression = FilterGroup(
                    operator=LogicalCombine.AND,
                    conditions=tuple(present_parts),  # type: ignore[arg-type]
                )

            nodes: list[object] = [ScanNode(id="scan1", sheet=sheet)]
            if filter_expression is not None:
                if isinstance(filter_expression, FilterGroup):
                    nodes.append(
                        FilterNode(id="filter1", condition_tree=filter_expression)
                    )
                else:
                    nodes.append(
                        FilterNode(
                            id="filter1",
                            conditions=(filter_expression,),
                            combine=LogicalCombine.AND,
                        )
                    )

            if intent in (Intent.AGGREGATE, Intent.FORMULA_WRITE):
                function = result.aggregate_function
                if function is None:
                    raise planning_error(
                        PlanRejectionReason.MISSING_PARAMETER,
                        "an aggregate function is required for this intent",
                        intent=intent.value,
                    )
                nodes.append(
                    AggregateNode(
                        id="aggregate1",
                        function=function,
                        field=aggregate_field,
                    )
                )

            if sort_keys:
                if intent is Intent.AGGREGATE:
                    raise planning_error(
                        PlanRejectionReason.INVALID_PLAN,
                        "an aggregate result is a scalar, not a table; sorting an "
                        "aggregate result is not supported",
                        intent=intent.value,
                        sort_key_count=len(sort_keys),
                    )
                nodes.append(
                    SortNode(id="sort1", keys=sort_keys, limit=sort_limit)
                )

            last_id = str(getattr(nodes[-1], "id"))
            if intent is Intent.FORMULA_WRITE:
                if result.sorts:
                    raise planning_error(
                        PlanRejectionReason.INVALID_PLAN,
                        "sorting is not part of the Phase 1 formula-write plan",
                    )
                target_sheet, target_cell = self._write_target(result, schema, sheet)
                nodes.append(
                    EmitNode(id="emit1", kind=EmitKind.FORMULA, source_node=last_id)
                )
                nodes.append(
                    WriteNode(
                        id="write1",
                        target_sheet=target_sheet,
                        target_cell=target_cell,
                        content=WriteContent.FORMULA,
                        source_node="emit1",
                    )
                )
            else:
                kind = EmitKind.VALUE if intent is Intent.AGGREGATE else EmitKind.TABLE
                nodes.append(EmitNode(id="emit1", kind=kind, source_node=last_id))

            node_tuple = tuple(nodes)  # type: ignore[arg-type]
            plan = OperationPlan(
                plan_id=self._plan_id(node_tuple),
                query=decision.raw_query,
                nodes=node_tuple,
            )
            return plan, all_traces
        except PlanningError as exc:
            # Preserve the traces recorded before the failure so the rejection
            # outcome can report the same evidence as a successful plan.
            raise with_traces(exc, all_traces) from exc
        except ValidationError as exc:
            raise with_traces(validation_error(exc), all_traces) from exc

    def _build_profile_plan(
        self,
        decision: ConfidenceDecision,
        schema: WorkbookSchema,
    ) -> tuple[OperationPlan, tuple[ResolutionTrace, ...]]:
        """Build the all-sheet person/entity profile plan.

        The AST is a normal ``Scan -> Filter -> Emit(TABLE)`` chain whose only
        predicate is a ``contains`` test against the best name-like column.
        That column fixes the scan/formula worksheet; the independent evaluator
        treats the predicate as a directive to search every worksheet with a
        case-insensitive partial match and return whole records.
        """

        result = decision.result
        profile = result.profile
        if profile is None:
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                "a profile request requires a person or entity name",
                intent=result.intent.value,
            )
        column = _profile_column(schema)
        if column is None:
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                "this workbook has no text column to search for a profile",
                intent=result.intent.value,
            )
        field = FieldRef(
            key=column.key,
            sheet=column.sheet,
            header=column.header_original
            or column.header_normalized
            or column.key,
        )
        condition = Condition(
            field=field,
            operator=ComparisonOperator.CONTAINS,
            value=profile.target,
        )
        nodes = (
            ScanNode(id="scan1", sheet=column.sheet),
            FilterNode(
                id="filter1",
                conditions=(condition,),
                combine=LogicalCombine.AND,
            ),
            EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="filter1"),
        )
        plan = OperationPlan(
            plan_id=self._plan_id(nodes),
            query=decision.raw_query,
            nodes=nodes,
        )
        return plan, ()

    def _build_lookup_plan(
        self,
        decision: ConfidenceDecision,
        schema: WorkbookSchema,
    ) -> tuple[OperationPlan, tuple[ResolutionTrace, ...]]:
        """Build the exact scalar lookup AST from Checkpoint 1 evidence."""

        result = decision.result
        lookup = result.lookup
        if lookup is None:
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                "a lookup decision requires structured lookup evidence",
                intent=result.intent.value,
            )

        blocker = _first_blocker(lookup.warnings)
        if blocker is not None:
            raise planning_error(
                _lookup_rejection_reason(blocker),
                f"lookup evidence blocks planning: {blocker}",
                evidence=blocker,
            )
        if lookup.mode is None:
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                "a lookup method is required (vlookup, xlookup or index match)",
                parameter="lookup_method",
            )
        if lookup.approximate:
            raise planning_error(
                PlanRejectionReason.INVALID_VALUE,
                "approximate lookup is not supported; only exact match is allowed",
                parameter="approximate",
                value=True,
            )
        if lookup.lookup_value is None:
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                "a lookup requires a non-null literal lookup value",
                parameter="lookup_value",
            )
        if lookup.lookup_field is None or lookup.return_field is None:
            missing = "lookup_field" if lookup.lookup_field is None else "return_field"
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                f"a lookup requires a resolved {missing} reference",
                parameter=missing,
            )
        if result.conditions or result.condition_group is not None:
            raise planning_error(
                PlanRejectionReason.INVALID_PLAN,
                "lookup plans cannot include filter conditions",
                intent=result.intent.value,
            )
        if result.sorts:
            raise planning_error(
                PlanRejectionReason.INVALID_PLAN,
                "lookup plans cannot include sort nodes",
                intent=result.intent.value,
                sort_count=len(result.sorts),
            )
        if result.aggregate_function is not None:
            raise planning_error(
                PlanRejectionReason.INVALID_PLAN,
                "lookup plans cannot include aggregate nodes",
                intent=result.intent.value,
                aggregate=result.aggregate_function.value,
            )

        scan_sheet, lookup_sheet = self._lookup_sheets(result, lookup, schema)
        resolver = FieldResolver(
            self.config,
            schema,
            preferred_sheet=lookup_sheet,
            resolutions=result.resolutions,
        )
        try:
            lookup_ref = resolver.resolve(lookup.lookup_field)
            return_ref = resolver.resolve(lookup.return_field)
            if lookup_ref.sheet != lookup_sheet or return_ref.sheet != lookup_sheet:
                raise planning_error(
                    PlanRejectionReason.INVALID_PLAN,
                    "lookup and return fields must resolve to the lookup source "
                    "worksheet",
                    sheet=lookup_sheet,
                    scan_sheet=scan_sheet,
                    lookup_field=lookup_ref.key,
                    return_field=return_ref.key,
                )

            lookup_column = schema.column_by_key(lookup_ref.key)
            return_column = schema.column_by_key(return_ref.key)
            if lookup_column is None or return_column is None:
                raise planning_error(
                    PlanRejectionReason.UNRESOLVED_FIELD,
                    "a lookup field is not present in the workbook schema",
                    lookup_field=lookup_ref.key,
                    return_field=return_ref.key,
                )
            column_type = getattr(lookup_column, "data_type")
            if not comparable_column_type(column_type):
                raise planning_error(
                    PlanRejectionReason.INVALID_FIELD_TYPE,
                    f"lookup field {lookup_ref.key!r} has unusable type "
                    f"{getattr(column_type, 'value', column_type)}",
                    field=lookup_ref.key,
                )
            self._check_lookup_literal(
                lookup.lookup_value,
                column_type,
                field_name=lookup_ref.key,
            )
            if (
                lookup.mode.value == LookupMode.VLOOKUP.value
                and getattr(return_column, "index") < getattr(lookup_column, "index")
            ):
                raise planning_error(
                    PlanRejectionReason.INVALID_VALUE,
                    "VLOOKUP requires the return column to be at or right of "
                    "the lookup column",
                    lookup_field=lookup_ref.key,
                    return_field=return_ref.key,
                    lookup_mode=lookup.mode.value,
                )

            nodes = (
                ScanNode(id="scan1", sheet=scan_sheet),
                LookupNode(
                    id="lookup1",
                    mode=LookupMode(lookup.mode.value),
                    lookup_value=lookup.lookup_value,
                    lookup_field=lookup_ref,
                    return_field=return_ref,
                    approximate=lookup.approximate,
                ),
                EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="lookup1"),
            )
            plan = OperationPlan(
                plan_id=self._plan_id(nodes),
                query=decision.raw_query,
                nodes=nodes,  # type: ignore[arg-type]
            )
            return plan, resolver.traces
        except PlanningError as exc:
            raise with_traces(exc, resolver.traces) from exc
        except ValidationError as exc:
            raise with_traces(validation_error(exc), resolver.traces) from exc

    def _build_pivot_plan(
        self,
        decision: ConfidenceDecision,
        schema: WorkbookSchema,
    ) -> tuple[OperationPlan, tuple[ResolutionTrace, ...]]:
        """Build the canonical Phase 4 ``Scan -> Pivot`` AST.

        ``PivotSpec`` is unresolved evidence. Every field is resolved through
        the workbook-aware resolver here; NLU extraction alone never proves that
        a column exists. Unstated aggregates and totals are not guessed.
        """

        result = decision.result
        pivot = result.pivot
        if pivot is None:
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                "a pivot decision requires structured pivot evidence",
                intent=result.intent.value,
            )

        blocker = next(
            (
                warning
                for warning in pivot.warnings
                if warning.startswith(_PIVOT_WARNING_PREFIXES)
            ),
            None,
        )
        if blocker is not None:
            raise planning_error(
                _pivot_rejection_reason(blocker),
                f"pivot evidence blocks planning: {blocker}",
                evidence=blocker,
            )
        self._check_pivot_evidence(pivot, result)

        sheet_hint = self._sheet_hint(result, schema)
        resolver = FieldResolver(
            self.config,
            schema,
            preferred_sheet=sheet_hint,
            resolutions=result.resolutions,
        )
        cache: dict[DetectedEntity, FieldRef] = {}

        def resolve(entity: DetectedEntity) -> FieldRef:
            if entity not in cache:
                cache[entity] = resolver.resolve(entity)
            return cache[entity]

        try:
            row_refs = tuple(resolve(entity) for entity in pivot.rows)
            column_refs = tuple(resolve(entity) for entity in pivot.columns)
            value_pairs = tuple(
                (resolve(item.field), item.function) for item in pivot.values
            )
            filter_conditions: list[Condition] = []
            for spec in pivot.filters:
                translated = translate_condition(spec, resolver)
                if not isinstance(translated, Condition):
                    raise planning_error(
                        PlanRejectionReason.INVALID_PLAN,
                        "pivot filters must be flat predicates without leaf "
                        "negation groups",
                        field=spec.field.raw_text,
                    )
                filter_conditions.append(translated)

            structural_refs = [
                *row_refs,
                *column_refs,
                *(condition.field for condition in filter_conditions),
            ]
            refs = [
                *structural_refs,
                *(field for field, _ in value_pairs),
            ]
            sheet = sheet_hint or self._infer_sheet(cache, schema)
            if any(ref.sheet != sheet for ref in refs):
                raise planning_error(
                    PlanRejectionReason.INVALID_PLAN,
                    "all pivot fields must resolve to one worksheet",
                    sheet=sheet,
                    fields=sorted({ref.key for ref in refs}),
                )

            structural_keys = [ref.key for ref in structural_refs]
            duplicates = sorted(
                {key for key in structural_keys if structural_keys.count(key) > 1}
            )
            if duplicates:
                raise planning_error(
                    PlanRejectionReason.AMBIGUOUS_FIELD,
                    "pivot row, column and filter fields must be distinct",
                    duplicate_fields=duplicates,
                )
            assignments = [
                f"{field.key}:{function.value}" for field, function in value_pairs
            ]
            duplicate_assignments = sorted(
                {
                    item
                    for item in assignments
                    if assignments.count(item) > 1
                }
            )
            if duplicate_assignments:
                raise planning_error(
                    PlanRejectionReason.AMBIGUOUS_FIELD,
                    "pivot value fields cannot repeat the same aggregate",
                    duplicate_assignments=duplicate_assignments,
                )

            for field in (*row_refs, *column_refs):
                self._check_pivot_field(field, schema, sheet, node_id="pivot1")
            aliases: list[str] = []
            values: list[PivotValue] = []
            for field, function in value_pairs:
                column = self._check_pivot_field(
                    field, schema, sheet, node_id="pivot1"
                )
                if function is not AggregateFunction.COUNT and getattr(
                    column, "data_type"
                ) is not ColumnType.NUMERIC:
                    raise planning_error(
                        PlanRejectionReason.INVALID_FIELD_TYPE,
                        f"pivot aggregate {function.value!r} requires a numeric "
                        f"field, got {getattr(column, 'data_type').value}",
                        node="pivot1",
                        field=field.key,
                        aggregate=function.value,
                    )
                base = (field.header or field.key).strip() or field.key
                alias = f"{base}_{function.value}"
                candidate = alias
                suffix = 2
                while candidate.casefold() in {item.casefold() for item in aliases}:
                    candidate = f"{alias}_{suffix}"
                    suffix += 1
                aliases.append(candidate)
                values.append(
                    PivotValue(field=field, function=function, alias=candidate)
                )

            totals = PivotTotals(
                rows=bool(pivot.totals.rows),
                columns=bool(pivot.totals.columns),
                grand=bool(pivot.totals.grand),
            )
            output_mode = (
                OutputMode.SUMMARY_TABLE
                if pivot.output_mode is None
                else pivot.output_mode
            )
            nodes = (
                ScanNode(id="scan1", sheet=sheet),
                PivotNode(
                    id="pivot1",
                    rows=row_refs,
                    columns=column_refs,
                    values=tuple(values),
                    filters=tuple(filter_conditions),
                    totals=totals,
                    output_mode=output_mode,
                ),
            )
            plan = OperationPlan(
                plan_id=self._plan_id(nodes),
                query=decision.raw_query,
                nodes=nodes,  # type: ignore[arg-type]
            )
            return plan, resolver.traces
        except PlanningError as exc:
            raise with_traces(exc, resolver.traces) from exc
        except ValidationError as exc:
            raise with_traces(validation_error(exc), resolver.traces) from exc

    def _check_pivot_evidence(
        self,
        pivot: PivotSpec,
        result: NLUResult,
    ) -> None:
        """Reject incomplete pivot evidence instead of filling it in."""

        if not pivot.rows:
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                "a pivot requires at least one row field",
                parameter="rows",
            )
        if not pivot.values:
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                "a pivot requires at least one value field",
                parameter="values",
            )
        if pivot.output_mode is OutputMode.RECIPE_ONLY:
            raise planning_error(
                PlanRejectionReason.INVALID_VALUE,
                "recipe-only pivot output is not supported; only summary_table "
                "output is available",
                parameter="output_mode",
                value=pivot.output_mode.value,
            )
        if pivot.output_mode not in (None, OutputMode.SUMMARY_TABLE):
            raise planning_error(
                PlanRejectionReason.INVALID_VALUE,
                f"unsupported pivot output mode {pivot.output_mode!r}",
                parameter="output_mode",
            )
        approved = {
            AggregateFunction.SUM,
            AggregateFunction.COUNT,
            AggregateFunction.AVERAGE,
            AggregateFunction.MIN,
            AggregateFunction.MAX,
        }
        for item in pivot.values:
            if item.function is None:
                raise planning_error(
                    PlanRejectionReason.MISSING_PARAMETER,
                    f"pivot value field {item.field.raw_text!r} has no explicit "
                    "aggregate; no aggregate is inferred",
                    field=item.field.raw_text,
                )
            if item.function not in approved:
                raise planning_error(
                    PlanRejectionReason.INVALID_VALUE,
                    f"pivot aggregate {item.function.value!r} is not approved",
                    aggregate=item.function.value,
                )
        if result.condition_group is not None or result.sorts:
            raise planning_error(
                PlanRejectionReason.INVALID_PLAN,
                "pivot plans cannot combine condition groups or sorting",
            )
        if result.conditions and tuple(result.conditions) != tuple(pivot.filters):
            raise planning_error(
                PlanRejectionReason.INVALID_PLAN,
                "pivot filters do not preserve the extracted filter evidence",
            )
        if (
            result.lookup is not None
            or result.join is not None
            or result.chart is not None
        ):
            raise planning_error(
                PlanRejectionReason.INVALID_PLAN,
                "pivot plans cannot combine lookup, join or chart operations",
            )
        if result.aggregate_function is not None and not any(
            item.function is result.aggregate_function for item in pivot.values
        ):
            raise planning_error(
                PlanRejectionReason.INVALID_PLAN,
                "the extracted aggregate is absent from the pivot value fields",
                aggregate=result.aggregate_function.value,
            )

    def _check_pivot_field(
        self,
        field: FieldRef,
        schema: WorkbookSchema,
        sheet: str,
        *,
        node_id: str,
    ) -> object:
        column = schema.column_by_key(field.key)
        if column is None or getattr(column, "sheet") != sheet:
            raise planning_error(
                PlanRejectionReason.UNRESOLVED_FIELD,
                f"pivot field {field.key!r} is not present in the scanned sheet",
                node=node_id,
                field=field.key,
                sheet=sheet,
            )
        column_type = getattr(column, "data_type")
        if not comparable_column_type(column_type):
            raise planning_error(
                PlanRejectionReason.INVALID_FIELD_TYPE,
                f"pivot field {field.key!r} has unusable type "
                f"{getattr(column_type, 'value', column_type)}",
                node=node_id,
                field=field.key,
            )
        return column

    def _build_chart_plan(
        self,
        decision: ConfidenceDecision,
        schema: WorkbookSchema,
    ) -> tuple[OperationPlan, tuple[ResolutionTrace, ...]]:
        """Build the deterministic Phase 3 ``Scan -> Chart`` AST."""

        result = decision.result
        chart = result.chart
        if chart is None:
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                "a chart decision requires structured chart evidence",
                intent=result.intent.value,
            )

        blocker = _first_blocker(chart.warnings)
        if blocker is not None:
            raise planning_error(
                _chart_rejection_reason(blocker),
                f"chart evidence blocks planning: {blocker}",
                evidence=blocker,
            )
        if (
            chart.chart_type is None
            or chart.chart_type not in _SUPPORTED_CHART_TYPES
        ):
            raise planning_error(
                PlanRejectionReason.INVALID_VALUE,
                "only explicit bar, column, line, pie, doughnut and area "
                "charts are supported",
                parameter="chart_type",
                value=None if chart.chart_type is None else chart.chart_type.value,
            )
        if (
            chart.chart_type in _SINGLE_VALUE_CHART_TYPES
            and len(chart.value_fields) != 1
        ):
            raise planning_error(
                PlanRejectionReason.INVALID_VALUE,
                f"{chart.chart_type.value} charts require exactly one value field",
                parameter="value_fields",
                value=len(chart.value_fields),
            )
        if chart.category_field is None:
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                "a chart requires exactly one category field",
                parameter="category_field",
            )
        if not chart.value_fields:
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                "a chart requires at least one numeric value field",
                parameter="value_fields",
            )
        if result.conditions or result.condition_group is not None:
            raise planning_error(
                PlanRejectionReason.INVALID_PLAN,
                "Chart plans cannot include filter conditions",
                intent=result.intent.value,
            )
        if (
            result.sorts
            or result.aggregate_function is not None
            or result.lookup is not None
            or result.join is not None
        ):
            raise planning_error(
                PlanRejectionReason.INVALID_PLAN,
                "Chart plans cannot combine sorting, aggregation, lookup or "
                "join operations",
                intent=result.intent.value,
            )

        sheet_hint = self._sheet_hint(result, schema)
        resolver = FieldResolver(
            self.config,
            schema,
            preferred_sheet=sheet_hint,
            resolutions=result.resolutions,
        )
        try:
            category_ref = resolver.resolve(chart.category_field)
            value_refs = tuple(
                resolver.resolve(entity) for entity in chart.value_fields
            )
            refs = (category_ref, *value_refs)
            cache = {
                chart.category_field: category_ref,
                **{
                    entity: ref
                    for entity, ref in zip(chart.value_fields, value_refs)
                },
            }
            sheet = sheet_hint or self._infer_sheet(cache, schema)
            if any(ref.sheet != sheet for ref in refs):
                raise planning_error(
                    PlanRejectionReason.INVALID_PLAN,
                    "all chart fields must resolve to one worksheet",
                    sheet=sheet,
                    fields=sorted({ref.key for ref in refs}),
                )

            value_keys = [ref.key for ref in value_refs]
            if len(set(value_keys)) != len(value_keys):
                raise planning_error(
                    PlanRejectionReason.AMBIGUOUS_FIELD,
                    "chart value fields must be distinct",
                    value_fields=value_keys,
                )
            if category_ref.key in value_keys:
                raise planning_error(
                    PlanRejectionReason.INVALID_PLAN,
                    "the chart category field cannot also be a value field",
                    field=category_ref.key,
                )
            self._check_chart_fields(
                category_ref,
                value_refs,
                schema,
                node_id="chart1",
            )

            nodes = (
                ScanNode(id="scan1", sheet=sheet),
                ChartNode(
                    id="chart1",
                    chart_type=ChartType(chart.chart_type.value),
                    category_field=category_ref,
                    value_fields=value_refs,
                    title=chart.title,
                    source_node="scan1",
                ),
            )
            plan = OperationPlan(
                plan_id=self._plan_id(nodes),
                query=decision.raw_query,
                nodes=nodes,  # type: ignore[arg-type]
            )
            return plan, resolver.traces
        except PlanningError as exc:
            raise with_traces(exc, resolver.traces) from exc
        except ValidationError as exc:
            raise with_traces(validation_error(exc), resolver.traces) from exc

    def _check_chart_fields(
        self,
        category: FieldRef,
        values: tuple[FieldRef, ...],
        schema: WorkbookSchema,
        *,
        node_id: str,
    ) -> None:
        """Check chart fields are schema-backed and value fields are numeric."""

        for field in (category, *values):
            column = schema.column_by_key(field.key)
            if column is None:
                raise planning_error(
                    PlanRejectionReason.UNRESOLVED_FIELD,
                    f"chart field {field.key!r} is not present in the workbook schema",
                    node=node_id,
                    field=field.key,
                )
            if column.sheet != field.sheet:
                raise planning_error(
                    PlanRejectionReason.UNRESOLVED_FIELD,
                    f"chart field {field.key!r} declares sheet {field.sheet!r} "
                    f"but the workbook has {column.sheet!r}",
                    node=node_id,
                    field=field.key,
                )
            if field.header and field.header != column.header_original:
                raise planning_error(
                    PlanRejectionReason.UNRESOLVED_FIELD,
                    f"chart field {field.key!r} has header {field.header!r} "
                    f"but the workbook has {column.header_original!r}",
                    node=node_id,
                    field=field.key,
                )
            column_type = getattr(column, "data_type")
            if not comparable_column_type(column_type):
                raise planning_error(
                    PlanRejectionReason.INVALID_FIELD_TYPE,
                    f"chart field {field.key!r} has unusable type "
                    f"{getattr(column_type, 'value', column_type)}",
                    node=node_id,
                    field=field.key,
                )
        for field in values:
            column = schema.column_by_key(field.key)
            column_type = getattr(column, "data_type")
            if column_type is not ColumnType.NUMERIC:
                raise planning_error(
                    PlanRejectionReason.INVALID_FIELD_TYPE,
                    f"chart value field {field.key!r} must be numeric, got "
                    f"{getattr(column_type, 'value', column_type)}",
                    node=node_id,
                    field=field.key,
                )

    def _build_join_plan(
        self,
        decision: ConfidenceDecision,
        schema: WorkbookSchema,
    ) -> tuple[OperationPlan, tuple[ResolutionTrace, ...]]:
        """Build the exact ``Scan -> Join -> Emit(TABLE)`` AST."""

        result = decision.result
        join = result.join
        if join is None:
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                "a join decision requires structured join evidence",
                intent=result.intent.value,
            )

        blocker = _first_blocker(join.warnings)
        if blocker is not None:
            raise planning_error(
                _join_rejection_reason(blocker),
                f"join evidence blocks planning: {blocker}",
                evidence=blocker,
            )
        if join.how is None or join.how not in set(JoinKind):
            raise planning_error(
                PlanRejectionReason.INVALID_VALUE,
                "only explicit INNER and LEFT joins are supported",
                parameter="how",
                value=None if join.how is None else join.how.value,
            )
        if join.left_sheet is None or join.right_sheet is None:
            missing = "left_sheet" if join.left_sheet is None else "right_sheet"
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                f"a join requires a resolved {missing} worksheet",
                parameter=missing,
            )
        if join.left_key is None or join.right_key is None:
            missing = "left_key" if join.left_key is None else "right_key"
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                f"a join requires a resolved {missing} field",
                parameter=missing,
            )
        if not join.projections:
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                "a join requires at least one explicit projected field",
                parameter="projections",
            )
        if result.conditions or result.condition_group is not None:
            raise planning_error(
                PlanRejectionReason.INVALID_PLAN,
                "join plans cannot include filter conditions",
                intent=result.intent.value,
            )
        if result.sorts or result.aggregate_function is not None or result.lookup is not None:
            raise planning_error(
                PlanRejectionReason.INVALID_PLAN,
                "join plans cannot combine sorting, aggregation or lookup operations",
                intent=result.intent.value,
            )

        left_sheet = self._named_sheet(
            join.left_sheet, schema, role="join left sheet"
        )
        right_sheet = self._named_sheet(
            join.right_sheet, schema, role="join right sheet"
        )
        if left_sheet.casefold() == right_sheet.casefold():
            raise planning_error(
                PlanRejectionReason.INVALID_PLAN,
                "a join requires two distinct worksheets",
                left_sheet=left_sheet,
                right_sheet=right_sheet,
            )

        left_resolver = FieldResolver(
            self.config,
            schema,
            preferred_sheet=left_sheet,
            resolutions=result.resolutions,
        )
        right_resolver = FieldResolver(
            self.config,
            schema,
            preferred_sheet=right_sheet,
            resolutions=result.resolutions,
        )

        def traces() -> tuple[ResolutionTrace, ...]:
            return left_resolver.traces + right_resolver.traces

        try:
            left_key = left_resolver.resolve(join.left_key)
            right_key = right_resolver.resolve(join.right_key)
            if left_key.sheet != left_sheet or right_key.sheet != right_sheet:
                raise planning_error(
                    PlanRejectionReason.INVALID_PLAN,
                    "join keys must resolve to their respective worksheets",
                    left_sheet=left_sheet,
                    right_sheet=right_sheet,
                    left_key=left_key.key,
                    right_key=right_key.key,
                )
            left_key_type = self._check_join_key(left_key, schema)
            right_key_type = self._check_join_key(right_key, schema)
            if left_key_type != right_key_type:
                raise planning_error(
                    PlanRejectionReason.INVALID_FIELD_TYPE,
                    "join keys must have the same workbook column type; "
                    "exact matching never coerces between types",
                    left_key=left_key.key,
                    right_key=right_key.key,
                    left_type=getattr(left_key_type, "value", left_key_type),
                    right_type=getattr(right_key_type, "value", right_key_type),
                )

            projections: list[JoinProjection] = []
            for projection in join.projections:
                field = self._resolve_join_projection(
                    projection,
                    left_resolver,
                    right_resolver,
                    left_sheet=left_sheet,
                    right_sheet=right_sheet,
                )
                projections.append(
                    JoinProjection(
                        field=field,
                        alias=projection.alias,
                        side="left" if field.sheet == left_sheet else "right",
                    )
                )
            aliases = [item.alias.casefold() for item in projections]
            if len(aliases) != len(set(aliases)):
                raise planning_error(
                    PlanRejectionReason.AMBIGUOUS_FIELD,
                    "join projection aliases must be unique case-insensitively",
                    aliases=aliases,
                )

            nodes = (
                ScanNode(id="scan1", sheet=left_sheet),
                JoinNode(
                    id="join1",
                    left_sheet=left_sheet,
                    right_sheet=right_sheet,
                    left_key=left_key,
                    right_key=right_key,
                    how=JoinHow(join.how.value),
                    projections=tuple(projections),
                ),
                EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="join1"),
            )
            plan = OperationPlan(
                plan_id=self._plan_id(nodes),
                query=decision.raw_query,
                nodes=nodes,  # type: ignore[arg-type]
            )
            return plan, traces()
        except PlanningError as exc:
            raise with_traces(exc, traces()) from exc
        except ValidationError as exc:
            raise with_traces(validation_error(exc), traces()) from exc

    def _check_join_key(self, field: FieldRef, schema: WorkbookSchema) -> object:
        column = schema.column_by_key(field.key)
        if column is None:
            raise planning_error(
                PlanRejectionReason.UNRESOLVED_FIELD,
                f"join key {field.key!r} is not present in the workbook schema",
                field=field.key,
            )
        column_type = getattr(column, "data_type")
        if not comparable_column_type(column_type):
            raise planning_error(
                PlanRejectionReason.INVALID_FIELD_TYPE,
                f"join key {field.key!r} has unusable type "
                f"{getattr(column_type, 'value', column_type)}",
                field=field.key,
            )
        return column_type

    @staticmethod
    def _resolve_join_projection(
        projection: JoinProjectionSpec,
        left_resolver: FieldResolver,
        right_resolver: FieldResolver,
        *,
        left_sheet: str,
        right_sheet: str,
    ) -> FieldRef:
        """Resolve one projection without guessing between two worksheets."""

        candidates: list[FieldRef] = []
        failures: list[PlanningError] = []
        sides = (
            (("left", left_resolver, left_sheet),)
            if projection.side == "left"
            else (("right", right_resolver, right_sheet),)
            if projection.side == "right"
            else (
                ("left", left_resolver, left_sheet),
                ("right", right_resolver, right_sheet),
            )
        )
        for _, resolver, sheet in sides:
            try:
                field = resolver.resolve(projection.field)
            except PlanningError as exc:
                failures.append(exc)
                continue
            if field.sheet == sheet:
                candidates.append(field)
        unique = {field.key: field for field in candidates}
        if len(unique) > 1:
            raise planning_error(
                PlanRejectionReason.AMBIGUOUS_FIELD,
                f"projection field {projection.field.raw_text!r} matches both "
                "join worksheets; qualify it as left.field or right.field",
                field=projection.field.raw_text,
                candidates=sorted(unique),
            )
        if unique:
            return next(iter(unique.values()))
        if failures:
            raise failures[0]
        raise planning_error(
            PlanRejectionReason.UNRESOLVED_FIELD,
            f"projection field {projection.field.raw_text!r} did not resolve to "
            "either join worksheet",
            field=projection.field.raw_text,
        )

    @staticmethod
    def _named_sheet(
        entity: DetectedEntity | None,
        schema: WorkbookSchema,
        *,
        role: str,
    ) -> str:
        """Bind one explicit sheet entity to its canonical workbook name."""

        if entity is None:
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                f"no worksheet was named for {role}",
                role=role,
            )
        target = _entity_text(entity)
        sheet = schema.sheet(target)
        if sheet is None:
            raise planning_error(
                PlanRejectionReason.UNRESOLVED_FIELD,
                f"{role} {target!r} is not in this workbook",
                role=role,
                sheet=target,
            )
        return sheet.name

    def _lookup_sheets(
        self,
        result: NLUResult,
        lookup: LookupSpec,
        schema: WorkbookSchema,
    ) -> tuple[str, str]:
        """Resolve the scan sheet and the lookup source sheet independently."""

        if lookup.context_sheet is not None:
            scan_sheet = self._named_sheet(
                lookup.context_sheet, schema, role="lookup context sheet"
            )
            if lookup.sheet is None:
                raise planning_error(
                    PlanRejectionReason.MISSING_PARAMETER,
                    "no worksheet was named for lookup source sheet; a "
                    "context sheet does not imply a separate lookup source",
                    role="lookup source sheet",
                    scan_sheet=scan_sheet,
                )
            source_sheet = self._named_sheet(
                lookup.sheet, schema, role="lookup source sheet"
            )
            return scan_sheet, source_sheet

        source_sheet = self._lookup_sheet(result, lookup, schema)
        return source_sheet, source_sheet

    def _lookup_sheet(
        self,
        result: NLUResult,
        lookup: LookupSpec,
        schema: WorkbookSchema,
    ) -> str:
        """Resolve the one worksheet that owns both lookup fields."""

        entities: list[DetectedEntity | None] = [lookup.sheet]
        entities.extend(
            entity for entity in result.entities if entity.kind is EntityKind.SHEET
        )
        names: set[str] = set()
        for entity in entities:
            if entity is None:
                continue
            target = _entity_text(entity).casefold()
            found = [
                sheet.name for sheet in schema.sheets if sheet.name.casefold() == target
            ]
            if not found:
                raise planning_error(
                    PlanRejectionReason.UNRESOLVED_FIELD,
                    f"lookup sheet {_entity_text(entity)!r} is not in this workbook",
                    sheet=_entity_text(entity),
                )
            names.update(found)

        ordered = sorted(names, key=str.casefold)
        if len(ordered) > 1:
            raise planning_error(
                PlanRejectionReason.AMBIGUOUS_FIELD,
                "more than one sheet was named for the lookup",
                sheets=ordered,
            )
        if ordered:
            return ordered[0]

        available = [sheet.name for sheet in schema.sheets]
        if len(available) == 1:
            return available[0]
        raise planning_error(
            PlanRejectionReason.MISSING_PARAMETER,
            "no worksheet was named and the workbook has more than one sheet",
            sheets=available,
        )

    @staticmethod
    def _check_lookup_literal(
        value: object,
        column_type: ColumnType,
        *,
        field_name: str,
    ) -> None:
        """Check exact-match literal type without coercing it."""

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
                field=field_name,
                column_type=getattr(column_type, "value", column_type),
                value=repr(value),
            )

    def _filter_expression(
        self,
        result: NLUResult,
        resolver: FieldResolver,
        cache: dict[DetectedEntity, FieldRef] | None = None,
    ) -> object | None:
        del cache  # translation uses the resolver with its own trace cache
        if result.condition_group is not None:
            return translate_group(result.condition_group, resolver)
        if not result.conditions:
            return None
        translated = tuple(
            translate_condition(condition, resolver)
            for condition in result.conditions
        )
        if len(translated) == 1:
            return translated[0]
        return FilterGroup(
            operator=LogicalCombine.AND,
            conditions=translated,  # type: ignore[arg-type]
        )

    def _aggregate_field(
        self,
        result: NLUResult,
        used_keys: set[tuple[object, ...]],
        resolve: Callable[[DetectedEntity], FieldRef],
    ) -> FieldRef | None:
        candidates: list[DetectedEntity] = []
        seen: set[str] = set()
        for entity in result.entities:
            if entity.kind is not EntityKind.COLUMN:
                continue
            if _warning_key(entity) in used_keys:
                continue
            target = _entity_text(entity).casefold()
            if not target or target in seen:
                continue
            seen.add(target)
            candidates.append(entity)

        refs = [resolve(entity) for entity in candidates]
        unique = {ref.key: ref for ref in refs}
        if len(unique) > 1:
            raise planning_error(
                PlanRejectionReason.AMBIGUOUS_FIELD,
                "more than one aggregate target column was supplied",
                candidates=sorted(unique),
            )
        if unique:
            return next(iter(unique.values()))
        if result.aggregate_function is not None and result.aggregate_function.value != "count":
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                f"{result.aggregate_function.value} requires an explicit target column",
            )
        return None

    def _sort_keys(
        self,
        result: NLUResult,
        resolve: Callable[[DetectedEntity], FieldRef],
    ) -> tuple[tuple[SortKey, ...], int | None]:
        keys: list[SortKey] = []
        limits: list[int] = []
        for spec in result.sorts:
            if spec.field is None:
                raise planning_error(
                    PlanRejectionReason.MISSING_PARAMETER,
                    "a sort has no resolved field; the AST cannot reference "
                    "an aggregate output as a sort key",
                )
            field = resolve(spec.field)
            keys.append(
                SortKey(
                    field=field,
                    ascending=spec.direction is SortDirection.ASCENDING,
                )
            )
            if spec.limit is not None:
                limits.append(spec.limit)
        if len(set(limits)) > 1:
            raise planning_error(
                PlanRejectionReason.INVALID_VALUE,
                "multiple sort limits disagree",
                limits=limits,
            )
        return tuple(keys), limits[0] if limits else None

    def _sheet_hint(self, result: NLUResult, schema: WorkbookSchema) -> str | None:
        matches: set[str] = set()
        for entity in result.entities:
            if entity.kind is not EntityKind.SHEET:
                continue
            target = _entity_text(entity).casefold()
            found = [
                sheet.name
                for sheet in schema.sheets
                if sheet.name.casefold() == target
            ]
            if not found:
                raise planning_error(
                    PlanRejectionReason.UNRESOLVED_FIELD,
                    f"sheet {_entity_text(entity)!r} is not in this workbook",
                    sheet=_entity_text(entity),
                )
            matches.update(found)
        ordered = sorted(matches, key=str.casefold)
        if len(ordered) > 1:
            raise planning_error(
                PlanRejectionReason.AMBIGUOUS_FIELD,
                "more than one sheet was named",
                sheets=ordered,
            )
        return ordered[0] if ordered else None

    def _infer_sheet(
        self,
        cache: dict[DetectedEntity, FieldRef],
        schema: WorkbookSchema,
    ) -> str:
        sheets = sorted({field.sheet for field in cache.values()})
        if len(sheets) > 1:
            raise planning_error(
                PlanRejectionReason.AMBIGUOUS_FIELD,
                "the plan spans more than one sheet",
                sheets=sheets,
            )
        if len(sheets) == 1:
            return sheets[0]
        available = [sheet.name for sheet in schema.sheets]
        if len(available) == 1:
            return available[0]
        raise planning_error(
            PlanRejectionReason.MISSING_PARAMETER,
            "no sheet was named and the workbook has more than one sheet",
            sheets=available,
        )

    def _write_target(
        self,
        result: NLUResult,
        schema: WorkbookSchema,
        sheet: str,
    ) -> tuple[str, str]:
        candidates: list[tuple[str | None, str]] = []
        seen: set[tuple[str | None, str]] = set()
        for entity in result.entities:
            if entity.kind not in (EntityKind.RANGE, EntityKind.VALUE):
                continue
            raw = _entity_text(entity)
            if "!" in raw:
                prefix, cell_text = raw.split("!", 1)
            else:
                prefix, cell_text = None, raw
            match = _CELL_RE.fullmatch(cell_text.strip())
            if match is None:
                continue
            normalized = (prefix.strip() or None, f"{match.group(1).upper()}{match.group(2)}")
            if normalized not in seen:
                seen.add(normalized)
                candidates.append(normalized)

        if not candidates:
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                "a formula write requires an explicit target cell",
            )
        if len(candidates) > 1:
            raise planning_error(
                PlanRejectionReason.AMBIGUOUS_FIELD,
                "more than one formula target cell was supplied",
                targets=[f"{prefix or sheet}!{cell}" for prefix, cell in candidates],
            )

        prefix, cell = candidates[0]
        if prefix is None:
            return sheet, cell
        match = [item for item in schema.sheets if item.name.casefold() == prefix.casefold()]
        if not match:
            raise planning_error(
                PlanRejectionReason.UNRESOLVED_FIELD,
                f"formula target sheet {prefix!r} is not in this workbook",
                sheet=prefix,
            )
        return match[0].name, cell

    def _plan_id(self, nodes: tuple[object, ...]) -> str:
        """Content-addressed id from the final AST (query/metadata-independent)."""

        return plan_id_from_ast(nodes)  # type: ignore[arg-type]


def plan_operation(
    decision: ConfidenceDecision,
    schema: WorkbookSchema,
    config: AppConfig | None = None,
) -> PlanningOutcome:
    """Functional entry point for planning a confidence decision."""

    return OperationPlanner(config).plan(decision, schema)


__all__ = ["OperationPlanner", "plan_operation"]
