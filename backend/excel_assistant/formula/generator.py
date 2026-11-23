"""Deterministic Phase 1 Excel formula generation (Step 7).

This module is a pure execution-boundary consumer: it accepts only a
:class:`~excel_assistant.schemas.planning.ValidatedPlan` token, never a raw
``OperationPlan``. Every generated formula is linted with the same function
registry used by the rest of the package before a :class:`FormulaSpec` is
returned.

Design rules:

* only Phase 1 node shapes are understood; anything else raises a typed error
  instead of being approximated;
* every function emitted is validated for arity, name and compatibility
  profile;
* no workbook file is opened and no value is computed here.

Formula linting checks structural syntax only (function names, arity, A1 shape
and nesting). It does not establish Excel calculation correctness; independent
values are produced by the separate pandas evaluator.
"""

from __future__ import annotations

import math
import re
from collections.abc import Iterator, Mapping
from dataclasses import dataclass
from typing import Final

from openpyxl.utils import column_index_from_string, range_boundaries

from excel_assistant.config import AppConfig
from excel_assistant.enums import FormulaCompatibility
from excel_assistant.errors import (
    ExecutionError,
    FormulaValidationError,
    PlanningError,
)
from excel_assistant.formula.functions import FunctionRegistry, get_default_registry
from excel_assistant.planning.a1 import parse_a1_cell, parse_a1_range
from excel_assistant.schemas.execution import FormulaSpec
from excel_assistant.schemas.nlu import AggregateFunction, ComparisonOperator
from excel_assistant.schemas.plan import (
    AggregateNode,
    Condition,
    EmitKind,
    EmitNode,
    FieldRef,
    FilterGroup,
    FilterNode,
    ScanNode,
    SortNode,
    WriteContent,
    WriteNode,
)
from excel_assistant.schemas.planning import (
    PlanRejectionReason,
    ValidatedPlan,
    require_validation_issued_plan,
    require_validated_plan,
)
from excel_assistant.schemas.workbook import ColumnType, WorkbookSchema

# ---------------------------------------------------------------------------
# Constants and small helpers
# ---------------------------------------------------------------------------

#: Functions introduced in modern Excel only. A legacy compatibility profile
#: must never produce a formula that contains one of them.
MODERN_ONLY_FUNCTIONS: Final[frozenset[str]] = frozenset(
    {
        "MINIFS",
        "MAXIFS",
        "IFS",
        "FILTER",
        "SORT",
        "SORTBY",
        "UNIQUE",
        "SEQUENCE",
        "XLOOKUP",
        "XMATCH",
    }
)

_IFS_FUNCTIONS: Final[dict[AggregateFunction, str]] = {
    AggregateFunction.SUM: "SUMIFS",
    AggregateFunction.AVERAGE: "AVERAGEIFS",
    AggregateFunction.COUNT: "COUNTIFS",
    AggregateFunction.MIN: "MINIFS",
    AggregateFunction.MAX: "MAXIFS",
}

_PLAIN_FUNCTIONS: Final[dict[AggregateFunction, str]] = {
    AggregateFunction.SUM: "SUM",
    AggregateFunction.AVERAGE: "AVERAGE",
    AggregateFunction.COUNT: "COUNT",
    AggregateFunction.MIN: "MIN",
    AggregateFunction.MAX: "MAX",
}

_CRITERION_PREFIX: Final[dict[ComparisonOperator, str]] = {
    ComparisonOperator.EQ: "",
    ComparisonOperator.NEQ: "<>",
    ComparisonOperator.GT: ">",
    ComparisonOperator.GTE: ">=",
    ComparisonOperator.LT: "<",
    ComparisonOperator.LTE: "<=",
}

_MASK_OPERATOR: Final[dict[ComparisonOperator, str]] = {
    ComparisonOperator.EQ: "=",
    ComparisonOperator.NEQ: "<>",
    ComparisonOperator.GT: ">",
    ComparisonOperator.GTE: ">=",
    ComparisonOperator.LT: "<",
    ComparisonOperator.LTE: "<=",
}

_ALLOWED_NODES: Final[tuple[type[object], ...]] = (
    ScanNode,
    FilterNode,
    AggregateNode,
    EmitNode,
    SortNode,
    WriteNode,
)

_A1_TOKEN_RE: Final[re.Pattern[str]] = re.compile(
    r"^([A-Z]{1,3})\$?([0-9]{1,9})(?::([A-Z]{1,3})\$?([0-9]{1,9}))?$"
)
_RANGE_PARTS_RE: Final[re.Pattern[str]] = re.compile(
    r"^([A-Z]{1,3})([0-9]{1,7})(?::([A-Z]{1,3})([0-9]{1,7}))?$"
)
_EXCEL_MAX_ROW: Final[int] = 1_048_576
_EXCEL_MAX_COL: Final[int] = 16_384


def _execution_error(message: str, **details: object) -> ExecutionError:
    return ExecutionError(message, details=details)


def _formula_error(message: str, **details: object) -> FormulaValidationError:
    return FormulaValidationError(message, details=details)


def _quote_sheet(name: str) -> str:
    """Return an always-safe, single-quoted Excel sheet reference."""

    return "'" + name.replace("'", "''") + "'"


def _format_number(value: int | float) -> str:
    if isinstance(value, int):
        return str(value)
    if value.is_integer():
        return str(int(value))
    return repr(value)


def _number_from(value: object, *, label: str) -> int | float:
    """Coerce a reference value to a finite Excel-usable number."""

    if isinstance(value, bool):
        raise _formula_error(
            f"{label} is boolean, but a numeric reference value is required",
            reason="invalid-reference-value",
            reference=label,
        )
    if isinstance(value, (int, float)):
        number = value
    elif isinstance(value, str):
        try:
            number = float(value.strip())
        except ValueError as exc:
            raise _formula_error(
                f"{label} is not numeric: {value!r}",
                reason="invalid-reference-value",
                reference=label,
            ) from exc
    else:
        raise _formula_error(
            f"{label} is not numeric: {type(value).__name__}",
            reason="invalid-reference-value",
            reference=label,
        )
    if isinstance(number, float) and not math.isfinite(number):
        raise _formula_error(
            f"{label} is not a finite number",
            reason="invalid-reference-value",
            reference=label,
        )
    return number


def _literal_for_mask(value: object) -> str:
    """Format a scalar for use inside a SUMPRODUCT comparison."""

    if value is None:
        return '""'
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)):
        return _format_number(value)
    return '"' + str(value).replace('"', '""') + '"'


def _criterion(operator: ComparisonOperator, value: object) -> str:
    """Format an IFS-style criterion (always an Excel text criteria value)."""

    prefix = _CRITERION_PREFIX[operator]
    if value is None:
        text = ""
    elif isinstance(value, bool):
        text = "TRUE" if value else "FALSE"
    elif isinstance(value, (int, float)):
        text = _format_number(value)
    else:
        text = str(value).replace('"', '""')
    return f'"{prefix}{text}"'


_CRITERIA_WILDCARDS: Final[frozenset[str]] = frozenset({"*", "?", "~"})
_CRITERIA_OPERATOR_PREFIXES: Final[tuple[str, ...]] = ("<>", ">=", "<=", "=", "<", ">")


def _has_excel_criteria_syntax(text: str) -> bool:
    """Return True when text would be parsed as an Excel criteria expression."""

    if any(char in text for char in _CRITERIA_WILDCARDS):
        return True
    return text.startswith(_CRITERIA_OPERATOR_PREFIXES)


def _condition_text_values(condition: Condition) -> tuple[str, ...]:
    values: list[str] = []
    for candidate in (condition.value, condition.upper_value, *condition.values):
        if isinstance(candidate, str):
            values.append(candidate)
    return tuple(values)


def _validate_condition(condition: Condition, context: "_FormulaContext") -> None:
    """Reject criteria whose Excel meaning cannot be mirrored deterministically."""

    if context.is_date_field(condition.field):
        raise _formula_error(
            "DATE filter criteria cannot be represented by a deterministic Excel formula",
            reason="unsupported-date-criteria",
            field=condition.field.key,
        )
    for text in _condition_text_values(condition):
        if _has_excel_criteria_syntax(text):
            raise _formula_error(
                f"Text criterion {text!r} uses Excel wildcard or operator syntax "
                "that cannot be reproduced consistently",
                reason="unsupported-text-criteria",
                field=condition.field.key,
                value=text,
            )


def _dedupe_values(values: tuple[object, ...]) -> tuple[object, ...]:
    """Remove repeated IN/NOT_IN values while preserving their original order."""

    try:
        return tuple(dict.fromkeys(values))
    except TypeError as exc:
        raise _formula_error(
            "Filter values must be hashable scalars",
            reason="unsupported-filter-values",
        ) from exc


def _mask_literal(cell_range: str, operator: ComparisonOperator, value: object) -> str:
    """Format a mask comparison with case-insensitive text semantics.

    Excel error cells in a criteria range propagate through direct comparisons
    and ``UPPER``. ``IFERROR`` maps them to a non-match, which is how the
    independent evaluator treats them. A negated group still sees the resulting
    zero and therefore keeps the same truth value as the evaluator.
    """

    operator_text = _MASK_OPERATOR[operator]
    if isinstance(value, str):
        escaped = value.replace('"', '""').upper()
        return f"IFERROR(UPPER({cell_range}){operator_text}\"{escaped}\",0)"
    return f"IFERROR({cell_range}{operator_text}{_literal_for_mask(value)},0)"


# ---------------------------------------------------------------------------
# Formula linting
# ---------------------------------------------------------------------------

_CONTROL_CHARS: Final[re.Pattern[str]] = re.compile(r"[\x00-\x1f\x7f]")
_BAD_REF_RE: Final[re.Pattern[str]] = re.compile(
    r"(?<![A-Za-z0-9_.])[0-9]{1,7}[A-Za-z]{1,3}(?![A-Za-z0-9_.])"
)


def _skip_quoted(formula: str, start: int, quote: str) -> int:
    """Return the index just after a quoted string; ``''`` escapes a quote."""

    index = start + 1
    while index < len(formula):
        char = formula[index]
        if char == quote:
            if index + 1 < len(formula) and formula[index + 1] == quote:
                index += 2
                continue
            return index + 1
        index += 1
    raise _formula_error(
        "Unterminated quoted section in formula",
        reason="invalid-formula",
        position=start,
    )


def _iter_significant_chars(formula: str) -> Iterator[str]:
    """Yield formula characters outside string literals and sheet names."""

    index = 0
    while index < len(formula):
        char = formula[index]
        if char == '"':
            index = _skip_quoted(formula, index, '"')
            continue
        if char == "'":
            index = _skip_quoted(formula, index, "'")
            continue
        yield char
        index += 1


def _check_parentheses(formula: str, max_depth: int) -> None:
    depth = 0
    deepest = 0
    for char in _iter_significant_chars(formula):
        if char == "(":
            depth += 1
            deepest = max(deepest, depth)
        elif char == ")":
            depth -= 1
            if depth < 0:
                raise _formula_error(
                    "Unbalanced parentheses in formula: unexpected ')'",
                    reason="unbalanced-parentheses",
                )
    if depth != 0:
        raise _formula_error(
            "Unbalanced parentheses in formula: unclosed '('",
            reason="unbalanced-parentheses",
            open_groups=depth,
        )
    if deepest > max_depth:
        raise _formula_error(
            f"Formula nesting depth {deepest} exceeds maximum {max_depth}",
            reason="nesting-depth",
            depth=deepest,
            max_depth=max_depth,
        )


def _count_call_args(formula: str, open_paren: int) -> int:
    """Count top-level arguments of the call starting at ``open_paren``."""

    depth = 0
    commas = 0
    any_content = False
    index = open_paren + 1
    while index < len(formula):
        char = formula[index]
        if char == '"':
            index = _skip_quoted(formula, index, '"')
            any_content = True
            continue
        if char == "'":
            index = _skip_quoted(formula, index, "'")
            any_content = True
            continue
        if char == "(":
            depth += 1
            any_content = True
        elif char == ")":
            if depth == 0:
                return 0 if not any_content else commas + 1
            depth -= 1
            any_content = True
        elif char == "," and depth == 0:
            commas += 1
            any_content = True
        elif not char.isspace():
            any_content = True
        index += 1
    raise _formula_error(
        "Unbalanced parentheses in formula call",
        reason="unbalanced-parentheses",
    )


def _validate_reference(reference: str) -> None:
    """Validate a plain A1 cell or rectangular range with openpyxl bounds."""

    cleaned = reference.replace("$", "").upper()
    match = _A1_TOKEN_RE.fullmatch(cleaned)
    if match is None:
        raise _formula_error(
            f"Invalid A1 reference in formula: {reference!r}",
            reason="invalid-reference",
            reference=reference,
        )
    try:
        min_col, min_row, max_col, max_row = range_boundaries(cleaned)
    except (ValueError, TypeError) as exc:
        raise _formula_error(
            f"Invalid A1 reference in formula: {reference!r}",
            reason="invalid-reference",
            reference=reference,
        ) from exc
    if (
        min_col < 1
        or max_col > _EXCEL_MAX_COL
        or min_row < 1
        or max_row > _EXCEL_MAX_ROW
    ):
        raise _formula_error(
            f"A1 reference is outside the Excel grid: {reference!r}",
            reason="invalid-reference",
            reference=reference,
        )


def _scan_references_and_functions(
    formula: str,
    registry: FunctionRegistry,
) -> tuple[str, ...]:
    """Check every call and plain A1 reference; return function names."""

    names: list[str] = []
    seen: set[str] = set()
    index = 0
    length = len(formula)
    while index < length:
        char = formula[index]
        if char == '"':
            index = _skip_quoted(formula, index, '"')
            continue
        if char == "'":
            index = _skip_quoted(formula, index, "'")
            continue
        if char == "$":
            index += 1
            continue
        if not (char.isalpha() or char == "_"):
            index += 1
            continue

        end = index
        while end < length and (
            formula[end].isalnum() or formula[end] in "._"
        ):
            end += 1
        word = formula[index:end]
        after = end
        while after < length and formula[after].isspace():
            after += 1

        if after < length and formula[after] == "(":
            name = word.upper()
            registry.require(name)
            registry.validate_call(name, _count_call_args(formula, after))
            if name not in seen:
                seen.add(name)
                names.append(name)
            # Continue after the word so nested calls are checked as well.
            index = end
            continue

        # A word immediately followed by '!' is a sheet name, not a reference.
        if after < length and formula[after] == "!":
            index = end
            continue

        reference: str | None = None
        finish = end
        if word.isalpha():
            digits_at = end
            if digits_at < length and formula[digits_at] == "$":
                digits_at += 1
            if digits_at < length and formula[digits_at].isdigit():
                digits_end = digits_at
                while digits_end < length and formula[digits_end].isdigit():
                    digits_end += 1
                reference = word + formula[end:digits_end]
                finish = digits_end
        elif re.fullmatch(r"[A-Za-z]{1,3}\$?[0-9]{1,9}", word) is not None:
            # The word scan consumes digits, so A0 / ZZZ99999999 land here.
            reference = word
        if reference is not None:
            if finish < length and formula[finish] == ":":
                second_start = finish + 1
                if second_start < length and formula[second_start] == "$":
                    second_start += 1
                letters_end = second_start
                while letters_end < length and formula[letters_end].isalpha():
                    letters_end += 1
                if letters_end < length and formula[letters_end] == "$":
                    letters_end += 1
                digits_end2 = letters_end
                while digits_end2 < length and formula[digits_end2].isdigit():
                    digits_end2 += 1
                if letters_end > second_start and digits_end2 > letters_end:
                    reference += ":" + formula[finish + 1 : digits_end2]
                    finish = digits_end2
                else:
                    raise _formula_error(
                        "Invalid incomplete A1 range in formula: "
                        f"{formula[index : finish + 1]!r}",
                        reason="invalid-reference",
                        reference=formula[index : finish + 1],
                    )
            _validate_reference(reference)
            index = finish
            continue

        index = end

    for match in _BAD_REF_RE.finditer("".join(_iter_significant_chars(formula))):
        raise _formula_error(
            f"Invalid A1 reference in formula: {match.group(0)!r}",
            reason="invalid-reference",
            reference=match.group(0),
        )
    return tuple(names)


def lint_formula(
    formula: str,
    config: AppConfig,
    *,
    registry: FunctionRegistry | None = None,
) -> tuple[str, ...]:
    """Lint an Excel formula and return checked function names in order.

    The returned tuple contains uppercase function names in first-appearance
    order. All failures use the typed :class:`FormulaError` hierarchy.
    """

    functions = registry if registry is not None else get_default_registry()
    if not isinstance(formula, str):
        raise _formula_error(
            "Formula must be a string",
            reason="invalid-formula",
            actual_type=type(formula).__name__,
        )
    if not formula.strip():
        raise _formula_error("Formula is empty", reason="invalid-formula")
    if not formula.startswith("="):
        raise _formula_error(
            "Formula must start with '='", reason="missing-equals"
        )
    if _CONTROL_CHARS.search(formula) is not None:
        raise _formula_error(
            "Formula contains control characters",
            reason="control-characters",
        )
    _check_parentheses(formula, config.formula.max_nesting_depth)
    return _scan_references_and_functions(formula, functions)


# ---------------------------------------------------------------------------
# Formula generation
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class _PlanShape:
    scan: ScanNode
    filter_expression: Condition | FilterGroup | None
    aggregate: AggregateNode
    emit: EmitNode
    write: WriteNode | None


@dataclass(frozen=True)
class _Bounds:
    start_row: int
    end_row: int
    start_column: str
    end_column: str
    explicit_range: str | None


def _filter_expression(node: FilterNode) -> Condition | FilterGroup | None:
    if node.condition_tree is not None:
        return node.condition_tree
    if not node.conditions:
        return None
    if node.combine.value == "and":
        if len(node.conditions) == 1:
            return node.conditions[0]
        return FilterGroup(operator=node.combine, conditions=node.conditions)
    return FilterGroup(operator=node.combine, conditions=node.conditions)


def _analyze_plan(nodes: tuple[object, ...]) -> _PlanShape | None:
    """Validate the supported Phase 1 node shapes and locate key nodes."""

    for node in nodes:
        if not isinstance(node, _ALLOWED_NODES):
            raise _execution_error(
                f"Formula generation does not support node kind "
                f"{getattr(node, 'node', type(node).__name__)!r}",
                reason="unsupported-node-sequence",
                node=getattr(node, "id", None),
            )

    scans = tuple(node for node in nodes if isinstance(node, ScanNode))
    filters = tuple(node for node in nodes if isinstance(node, FilterNode))
    aggregates = tuple(node for node in nodes if isinstance(node, AggregateNode))
    sorts = tuple(node for node in nodes if isinstance(node, SortNode))
    emits = tuple(node for node in nodes if isinstance(node, EmitNode))
    writes = tuple(node for node in nodes if isinstance(node, WriteNode))
    if len(scans) != 1:
        raise _execution_error(
            "Formula generation requires exactly one scan node",
            reason="unsupported-node-sequence",
            scan_count=len(scans),
        )
    if len(filters) > 1:
        raise _execution_error(
            "Formula generation supports at most one filter node",
            reason="unsupported-node-sequence",
            filter_count=len(filters),
        )
    if len(emits) != 1:
        raise _execution_error(
            "Formula generation requires exactly one emit node",
            reason="unsupported-node-sequence",
            emit_count=len(emits),
        )
    if len(sorts) > 1:
        raise _execution_error(
            "Formula generation supports at most one sort node",
            reason="unsupported-node-sequence",
            sort_count=len(sorts),
        )
    if len(writes) > 1:
        raise _execution_error(
            "Formula generation supports at most one write node",
            reason="unsupported-node-sequence",
            write_count=len(writes),
        )

    scan = scans[0]
    emit = emits[0]
    write = writes[0] if writes else None
    if emit.kind is EmitKind.TABLE:
        # A table emit is executed by the evaluator, not by a single formula.
        # Sorting belongs to that evaluated frame, so no Excel SORT formula is
        # needed (or produced) here.
        return None
    if sorts:
        raise _execution_error(
            "Formula generation does not support sorting a scalar formula",
            reason="unsupported-node-sequence",
            node=sorts[0].id,
        )
    if write is not None:
        if nodes.index(write) < nodes.index(emit):
            raise _execution_error(
                "A write node must follow its emit node",
                reason="unsupported-node-sequence",
            )
        if write.content is WriteContent.VALUES:
            if emit.kind is EmitKind.FORMULA:
                raise _execution_error(
                    "A formula emit cannot be written as static values",
                    reason="unsupported-node-sequence",
                )
            # A values write needs no Excel formula.
            return None
    if emit.kind is EmitKind.FORMULA and write is None:
        raise _execution_error(
            "A formula emit must be followed by a formula write",
            reason="unsupported-node-sequence",
        )

    source_node = None
    if emit.source_node is not None:
        for node in nodes:
            if getattr(node, "id", None) == emit.source_node:
                source_node = node
                break
    if isinstance(source_node, AggregateNode):
        aggregate = source_node
    elif aggregates:
        aggregate = aggregates[-1]
    else:
        raise _execution_error(
            "Formula generation requires an aggregate node",
            reason="unsupported-node-sequence",
        )
    if nodes.index(emit) < nodes.index(aggregate):
        raise _execution_error(
            "An emit node must follow its aggregate node",
            reason="unsupported-node-sequence",
        )
    filter_node = filters[0] if filters else None
    if filter_node is not None and nodes.index(filter_node) > nodes.index(aggregate):
        raise _execution_error(
            "A filter node must precede the aggregate it feeds",
            reason="unsupported-node-sequence",
        )
    return _PlanShape(
        scan=scan,
        filter_expression=_filter_expression(filter_node) if filter_node else None,
        aggregate=aggregate,
        emit=emit,
        write=write,
    )


class _FormulaContext:
    """Range and reference resolution for one validated plan."""

    def __init__(
        self,
        shape: _PlanShape,
        schema: WorkbookSchema,
        reference_values: Mapping[str, object] | None,
    ) -> None:
        self.scan = shape.scan
        sheet = schema.sheet(shape.scan.sheet)
        if sheet is None:
            raise _execution_error(
                f"Scan sheet {shape.scan.sheet!r} is absent from the workbook schema",
                reason="unresolved-sheet",
                sheet=shape.scan.sheet,
            )
        self.sheet_name = sheet.name
        self.schema = schema
        self.sheet = sheet
        self.reference_values = reference_values
        self.header = sheet.header_config or schema.header_config
        self.header_end = self.header.start_row + self.header.row_count - 1
        self.data_start = self.header_end + 1
        self.bounds = self._resolve_bounds()

    def _resolve_bounds(self) -> _Bounds:
        scan = self.scan
        if scan.cell_range is not None:
            try:
                canonical = parse_a1_range(scan.cell_range, node_id=scan.id)
            except PlanningError as exc:
                raise _execution_error(
                    exc.message, reason="invalid-scan-range", **exc.details
                ) from exc
            match = _RANGE_PARTS_RE.fullmatch(canonical)
            if match is None:  # pragma: no cover - guarded by parse_a1_range
                raise _execution_error(
                    f"Scan range {canonical!r} is not a canonical A1 range",
                    reason="invalid-scan-range",
                )
            start_col = match.group(1)
            range_start_row = int(match.group(2))
            end_col = match.group(3) or start_col
            end_row = int(match.group(4) or match.group(2))
            start_row = range_start_row
            if (
                range_start_row <= self.header_end
                and end_row >= self.header.start_row
            ):
                start_row = max(range_start_row, self.data_start)
            if start_row > end_row:
                raise _execution_error(
                    f"Scan range {canonical!r} has no data rows after header clipping",
                    reason="empty-data-range",
                    sheet=self.sheet_name,
                    cell_range=canonical,
                    data_start=self.data_start,
                )
            if start_row != range_start_row:
                canonical = (
                    f"{start_col}{start_row}"
                    + (f":{end_col}{end_row}" if match.group(3) else "")
                )
            return _Bounds(start_row, end_row, start_col, end_col, canonical)

        start_row = self.data_start
        end_row = start_row + self.sheet.row_count - 1
        if self.sheet.row_count <= 0 or end_row < start_row:
            raise _execution_error(
                "Workbook schema has no derivable data rows for this scan",
                reason="empty-data-range",
                sheet=self.sheet_name,
                start_row=start_row,
                row_count=self.sheet.row_count,
            )
        try:
            parse_a1_cell(f"A{start_row}", node_id=scan.id)
            parse_a1_cell(f"A{end_row}", node_id=scan.id)
        except PlanningError as exc:
            raise _execution_error(
                exc.message, reason="invalid-data-range", **exc.details
            ) from exc
        columns = sorted(self.sheet.columns, key=lambda column: column.index)
        if not columns:
            raise _execution_error(
                "Workbook schema has no addressable columns for this scan",
                reason="empty-data-range",
                sheet=self.sheet_name,
            )
        return _Bounds(
            start_row=start_row,
            end_row=end_row,
            start_column=columns[0].column_letter.upper(),
            end_column=columns[-1].column_letter.upper(),
            explicit_range=None,
        )

    def _column_letter(self, field: FieldRef) -> str:
        column = self.schema.column_by_key(field.key)
        if column is not None:
            if column.sheet != self.sheet_name:
                raise _execution_error(
                    f"Field {field.key!r} belongs to sheet {column.sheet!r}, "
                    f"but the plan scans {self.sheet_name!r}",
                    reason="field-scope-mismatch",
                    field=field.key,
                )
            letter = column.column_letter.upper()
        else:
            candidate = field.key.split("!", 1)[1] if "!" in field.key else field.key
            candidate = candidate.strip().upper()
            if re.fullmatch(r"[A-Z]{1,3}", candidate) is None:
                raise _execution_error(
                    f"Cannot resolve field {field.key!r} to a column letter",
                    reason="unresolved-field",
                    field=field.key,
                )
            try:
                parse_a1_cell(f"{candidate}1", node_id=self.scan.id)
            except PlanningError as exc:
                raise _execution_error(
                    exc.message, reason="unresolved-field", **exc.details
                ) from exc
            letter = candidate
        if self.bounds.explicit_range is not None:
            min_col, _, max_col, _ = range_boundaries(self.bounds.explicit_range)
            index = column_index_from_string(letter)
            if index < min_col or index > max_col:
                raise _execution_error(
                    f"Field {field.key!r} resolves to column {letter}, which is "
                    f"outside scan range {self.bounds.explicit_range!r}",
                    reason="field-scope-mismatch",
                    field=field.key,
                    cell_range=self.bounds.explicit_range,
                )
        return letter

    def is_date_field(self, field: FieldRef) -> bool:
        column = self.schema.column_by_key(field.key)
        return column is not None and column.data_type is ColumnType.DATE

    def _qualified(self, start_column: str, end_column: str) -> str:
        sheet = _quote_sheet(self.sheet_name)
        start = f"{start_column}{self.bounds.start_row}"
        end = f"{end_column}{self.bounds.end_row}"
        return f"{sheet}!{start}:{end}"

    def field_range(self, field: FieldRef) -> str:
        letter = self._column_letter(field)
        return self._qualified(letter, letter)

    def value_range(self, field: FieldRef | None) -> str:
        if field is None:
            raise _execution_error(
                "Aggregate requires a target field for a column range",
                reason="missing-aggregate-field",
            )
        return self.field_range(field)

    def count_range(self) -> str:
        if self.bounds.explicit_range is not None:
            return f"{_quote_sheet(self.sheet_name)}!{self.bounds.explicit_range}"
        return self._qualified(self.bounds.start_column, self.bounds.end_column)

    def numeric_column_ranges(self) -> tuple[str, ...]:
        """One row-aligned range per in-scope column for numeric-only counts."""

        columns = sorted(self.sheet.columns, key=lambda column: column.index)
        if self.bounds.explicit_range is not None:
            min_col, _, max_col, _ = range_boundaries(self.bounds.explicit_range)
            columns = [
                column
                for column in columns
                if min_col <= column.index + 1 <= max_col
            ]
        ranges = tuple(
            self._qualified(column.column_letter.upper(), column.column_letter.upper())
            for column in columns
            if column.column_letter
        )
        if not ranges:
            raise _execution_error(
                "Scan range has no addressable columns for a numeric count",
                reason="empty-data-range",
                sheet=self.sheet_name,
            )
        return ranges

    def reference_number(self, node_id: str) -> int | float:
        if self.reference_values is None or node_id not in self.reference_values:
            raise _formula_error(
                f"Condition references node {node_id!r}, but no numeric "
                "reference value was supplied",
                reason="missing-reference-value",
                reference_node=node_id,
            )
        return _number_from(
            self.reference_values[node_id], label=f"reference node {node_id!r}"
        )


def _flatten_and(
    expression: Condition | FilterGroup,
) -> list[Condition] | None:
    """Return leaf conditions for an AND-only expression, else ``None``."""

    if isinstance(expression, Condition):
        return [expression]
    if expression.negated or expression.operator.value != "and":
        return None
    leaves: list[Condition] = []
    for child in expression.conditions:
        child_leaves = _flatten_and(child)
        if child_leaves is None:
            return None
        leaves.extend(child_leaves)
    return leaves


def _condition_alternatives(
    condition: Condition,
    context: _FormulaContext,
) -> tuple[tuple[tuple[str, str], ...], ...]:
    """IFS criteria alternatives; each alternative is a set of AND criteria."""

    _validate_condition(condition, context)
    cell_range = context.field_range(condition.field)
    operator = condition.operator
    if condition.reference_node is not None:
        number = context.reference_number(condition.reference_node)
        return (((cell_range, _criterion(operator, number)),),)
    if operator is ComparisonOperator.BETWEEN:
        return (
            (
                (cell_range, _criterion(ComparisonOperator.GTE, condition.value)),
                (cell_range, _criterion(ComparisonOperator.LTE, condition.upper_value)),
            ),
        )
    if operator is ComparisonOperator.NOT_IN:
        return (
            tuple(
                (cell_range, _criterion(ComparisonOperator.NEQ, value))
                for value in _dedupe_values(tuple(condition.values))
            ),
        )
    if operator is ComparisonOperator.IN:
        return tuple(
            ((cell_range, _criterion(ComparisonOperator.EQ, value)),)
            for value in _dedupe_values(tuple(condition.values))
        )
    return (((cell_range, _criterion(operator, condition.value)),),)


def _condition_mask_parts(
    condition: Condition,
    context: _FormulaContext,
) -> list[str]:
    _validate_condition(condition, context)
    cell_range = context.field_range(condition.field)
    operator = condition.operator
    if condition.reference_node is not None:
        value: object = context.reference_number(condition.reference_node)
    else:
        value = condition.value

    if operator is ComparisonOperator.BETWEEN:
        low = condition.value if condition.reference_node is None else value
        return [
            _mask_literal(cell_range, ComparisonOperator.GTE, low),
            _mask_literal(cell_range, ComparisonOperator.LTE, condition.upper_value),
        ]
    if operator is ComparisonOperator.NOT_IN:
        return [
            _mask_literal(cell_range, ComparisonOperator.NEQ, item)
            for item in _dedupe_values(tuple(condition.values))
        ]
    if operator is ComparisonOperator.IN:
        comparisons = [
            _mask_literal(cell_range, ComparisonOperator.EQ, item)
            for item in _dedupe_values(tuple(condition.values))
        ]
        return ["(" + "+".join(comparisons) + ">0)"]
    return [_mask_literal(cell_range, operator, value)]


def _mask(expression: Condition | FilterGroup, context: _FormulaContext) -> str:
    if isinstance(expression, Condition):
        parts = _condition_mask_parts(expression, context)
        if len(parts) == 1:
            return parts[0]
        return "(" + "*".join(parts) + ")"
    children = tuple(_mask(child, context) for child in expression.conditions)
    if expression.operator.value == "and":
        combined = "(" + "*".join(children) + ")"
    else:
        combined = "(" + "+".join(children) + ">0)"
    if expression.negated:
        return f"(1-{combined})"
    return combined


def _compatibility_checked(name: str, config: AppConfig) -> str:
    function = name.upper()
    profile = config.formula.compatibility
    if function in MODERN_ONLY_FUNCTIONS and profile is FormulaCompatibility.LEGACY:
        reason = PlanRejectionReason.FORMULA_COMPATIBILITY.value
        error = _formula_error(
            f"Function {function} requires modern Excel compatibility, but the "
            f"configured profile is {profile.value}",
            code=reason,
            reason=reason,
            function=function,
            compatibility=profile.value,
            required_compatibility=FormulaCompatibility.MODERN.value,
        )
        error.code = reason
        raise error
    return function


def generate_formula(
    plan: ValidatedPlan,
    schema: WorkbookSchema,
    config: AppConfig,
    *,
    registry: FunctionRegistry | None = None,
    reference_values: Mapping[str, object] | None = None,
) -> FormulaSpec | None:
    """Generate a linted :class:`FormulaSpec` for a validated Phase 1 plan.

    Returns ``None`` when the plan emits a table or writes static values,
    because neither needs an Excel formula. Unsupported node shapes raise a
    typed :class:`ExecutionError` rather than being approximated.
    """

    validated = require_validated_plan(plan)
    require_validation_issued_plan(validated)
    shape = _analyze_plan(validated.plan.nodes)
    if shape is None:
        return None

    context = _FormulaContext(shape, schema, reference_values)
    aggregate_function = shape.aggregate.function
    if aggregate_function not in _IFS_FUNCTIONS:  # pragma: no cover - enum guard
        raise _execution_error(
            f"Unsupported aggregate function {aggregate_function.value!r}",
            reason="unsupported-aggregate",
        )
    ifs_name = _IFS_FUNCTIONS[aggregate_function]
    plain_name = _PLAIN_FUNCTIONS[aggregate_function]

    used: list[str] = []

    def note(name: str) -> str:
        function = _compatibility_checked(name, config)
        used.append(function)
        return function

    expression = shape.filter_expression
    if expression is None:
        if aggregate_function is AggregateFunction.COUNT:
            count_target = (
                context.count_range()
                if shape.aggregate.field is None
                else context.value_range(shape.aggregate.field)
            )
            formula = f"={note('COUNT')}({count_target})"
        else:
            formula = (
                f"={note(plain_name)}("
                f"{context.value_range(shape.aggregate.field)})"
            )
        filter_note = "no filters"
    else:
        leaves = _flatten_and(expression)
        # Filtered COUNT must use the numeric mask form. COUNTIFS counts the
        # criteria-range cells, whereas the independent evaluator counts numeric
        # cells of the aggregate field (or all in-scope numeric columns when the
        # aggregate has no field).
        if leaves is not None and aggregate_function is not AggregateFunction.COUNT:
            combinations: tuple[tuple[tuple[str, str], ...], ...] = ((),)
            for condition in leaves:
                alternatives = _condition_alternatives(condition, context)
                combinations = tuple(
                    base + alternative
                    for base in combinations
                    for alternative in alternatives
                )
            if not combinations:
                raise _execution_error(
                    "Filter produced no criteria", reason="unsupported-filter"
                )
            calls: list[str] = []
            ifs_function = note(ifs_name)
            for criteria in combinations:
                arguments = [
                    f"{cell_range},{criterion}" for cell_range, criterion in criteria
                ]
                if aggregate_function is not AggregateFunction.COUNT:
                    arguments.insert(0, context.value_range(shape.aggregate.field))
                calls.append(f"{ifs_function}({','.join(arguments)})")
            if len(calls) == 1:
                formula = "=" + calls[0]
            else:
                formula = "=(" + "+".join(calls) + ")"
            filter_note = f"{len(leaves)} AND filter condition(s)"
        else:
            if aggregate_function in (
                AggregateFunction.MIN,
                AggregateFunction.MAX,
            ):
                name = ifs_name
                raise _formula_error(
                    f"{name} cannot represent an OR filter; use SUM, AVERAGE "
                    "or COUNT for OR conditions",
                    reason="formula-compatibility",
                    code=PlanRejectionReason.FORMULA_COMPATIBILITY.value,
                    function=name,
                    unsupported="or-filter",
                )
            product = note("SUMPRODUCT")
            mask = _mask(expression, context)
            if aggregate_function is AggregateFunction.SUM:
                value_range = context.value_range(shape.aggregate.field)
                formula = f"={product}({mask}*{value_range})"
            elif aggregate_function is AggregateFunction.COUNT:
                if shape.aggregate.field is not None:
                    count_ranges = (context.value_range(shape.aggregate.field),)
                else:
                    count_ranges = context.numeric_column_ranges()
                numeric_parts = [
                    f"{product}({mask}*ISNUMBER({count_range}))"
                    for count_range in count_ranges
                ]
                formula = (
                    "=" + numeric_parts[0]
                    if len(numeric_parts) == 1
                    else "=(" + "+".join(numeric_parts) + ")"
                )
            else:
                value_range = context.value_range(shape.aggregate.field)
                selected = f"{product}({mask}*{value_range})"
                denom = f"{product}({mask}*ISNUMBER({value_range}))"
                formula = f"={selected}/{denom}"
            filter_note = "OR filter mask"

    functions_used = lint_formula(formula, config, registry=registry)
    profile = config.formula.compatibility
    explanation = (
        f"Generated {aggregate_function.value.upper()} formula over "
        f"{context.sheet_name!r} with {filter_note}; "
        f"compatibility profile: {profile.value}; "
        f"functions checked: {', '.join(functions_used) or 'none'}."
    )
    if shape.write is None:
        target_sheet = context.sheet_name
        target_cell = None
    else:
        target_sheet = shape.write.target_sheet
        target_cell = shape.write.target_cell
        if shape.emit.kind is EmitKind.FORMULA and target_cell is None:
            raise _execution_error(
                "A formula write requires a target cell",
                reason="missing-target-cell",
                node=shape.write.id,
            )
        if target_cell is not None:
            try:
                target_cell = parse_a1_cell(target_cell, node_id=shape.write.id)
            except PlanningError as exc:
                raise _execution_error(
                    exc.message, reason="invalid-target-cell", **exc.details
                ) from exc
    return FormulaSpec(
        formula=formula,
        target_sheet=target_sheet,
        target_cell=target_cell,
        explanation=explanation,
        functions_used=functions_used,
        compatibility=profile,
    )


#: Backwards-compatible name used by execution callers.
generate_formula_spec = generate_formula


__all__ = [
    "MODERN_ONLY_FUNCTIONS",
    "generate_formula",
    "generate_formula_spec",
    "lint_formula",
]
