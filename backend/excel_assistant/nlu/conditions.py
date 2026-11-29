"""Rule-based extraction of filter conditions.

The parser is intentionally narrow: it only creates a :class:`ConditionSpec`
when it has an explicit field and an explicit operator. A phrase such as
``"employees in IT"`` does not name the column that contains ``IT``; instead
of inventing ``department``, the parser returns value evidence plus an
``unresolved-filter-field`` warning for workbook-aware resolution later.

Negation is canonicalised before a condition is built:

* ``department is not IT`` -> ``neq``
* ``department not in IT`` -> ``not_in``
* ``salary is not greater than 50000`` -> ``lte``
* ``salary not between 10 and 20`` -> ``between`` with predicate negation
* ``not (A and B)`` -> a negated :class:`ConditionGroup`
"""

from __future__ import annotations

import re
from collections.abc import Iterator
from contextlib import contextmanager
from dataclasses import dataclass, field
from typing import Final, TypeAlias

from excel_assistant.errors import QueryTooComplexError
from excel_assistant.nlu.negation import (
    COMPARISON_PHRASES,
    NegationAnalysis,
    comparison_operator,
    detect_negation,
)
from excel_assistant.nlu.preprocessing import PreprocessedQuery
from excel_assistant.nlu.values import (
    parse_scalar,
    split_value_list,
    strip_value_punctuation,
)
from excel_assistant.schemas.nlu import (
    ComparisonOperator,
    ConditionGroup,
    ConditionSpec,
    DetectedEntity,
    EntityKind,
    EntitySource,
    LogicalOperator,
    NegationScope,
)

ConditionNode: TypeAlias = ConditionSpec | ConditionGroup

#: Default bound on nested parser calls. Each predicate continuation costs
#: several Python frames, so this stays well below the interpreter recursion
#: limit while still accepting realistic multi-clause filters.
DEFAULT_MAX_PARSE_DEPTH: Final[int] = 250

_ROW_NOUNS: Final[frozenset[str]] = frozenset(
    {
        "row",
        "rows",
        "record",
        "records",
        "employee",
        "employees",
        "customer",
        "customers",
        "product",
        "products",
        "item",
        "items",
        "entry",
        "entries",
        "person",
        "people",
        "staff",
        "data",
        "table",
        "tables",
        "sheet",
        "sheets",
        "column",
        "columns",
        "header",
        "headers",
        "field",
        "fields",
        "cell",
        "cells",
    }
)

#: Words that terminate a literal value when they follow it. They introduce
#: either a field name ("the IT department") or a later clause ("sorted by").
_VALUE_TRAILING_WORDS: Final[frozenset[str]] = frozenset(
    {
        "department",
        "departments",
        "location",
        "locations",
        "region",
        "regions",
        "city",
        "cities",
        "month",
        "months",
        "year",
        "years",
        "category",
        "categories",
        "product",
        "products",
        "office",
        "offices",
        "sort",
        "sorted",
        "sorting",
        "order",
        "ordered",
        "ordering",
        "arrange",
        "arranged",
        "rank",
        "ranked",
        "by",
        "direction",
    }
)

_VALUE_LEADING_ARTICLES: Final[frozenset[str]] = frozenset({"the", "a", "an"})

_FIELD_FILLERS: Final[frozenset[str]] = frozenset(
    {
        "please",
        "show",
        "list",
        "display",
        "find",
        "get",
        "select",
        "return",
        "give",
        "fetch",
        "filter",
        "me",
        "all",
        "the",
        "only",
        "also",
        "and",
        "or",
        "but",
        "where",
        "with",
        "having",
        "whose",
        "that",
        "who",
        "which",
        "in",
        "of",
    }
)

_INVALID_FIELD_WORDS: Final[frozenset[str]] = frozenset(
    {
        "is",
        "are",
        "was",
        "were",
        "equals",
        "equal",
        "not",
        "no",
        "greater",
        "less",
        "more",
        "fewer",
        "over",
        "under",
        "above",
        "below",
        "between",
        "than",
        "sort",
        "sorted",
        "order",
        "ordered",
        "group",
        "by",
        "descending",
        "ascending",
        "desc",
        "asc",
        "top",
        "bottom",
        "first",
        "last",
        # Question words and command verbs can never begin a column name in a
        # filter clause; without this guard "what is the average salary"
        # becomes the predicate ``what = "the average salary"``.
        "what",
        "which",
        "who",
        "whom",
        "whose",
        "how",
        "when",
        "where",
        "why",
        "whether",
        "many",
        "much",
        "there",
        "here",
        "write",
        "writes",
        "writing",
        "add",
        "insert",
        "create",
        "make",
        "generate",
        "put",
        "place",
        "enter",
        "use",
        "using",
        "include",
        "including",
        "return",
        "give",
        "show",
        "showing",
        "list",
        "listing",
        "display",
        "find",
        "get",
        "fetch",
        "select",
        "formula",
        # Command verbs must not become the first word of a filter field. The
        # aggregate cue that follows ("calculate average salary") is a verb
        # phrase, not a column named "calculate average salary".
        "calculate",
        "calculates",
        "calculating",
        "compute",
        "computes",
        "computing",
        "determine",
        "determines",
        "determining",
        # Participles after a row noun ("employees earning ...") are command
        # text, not part of a column name.
        "earning",
        "making",
        "receiving",
        "paid",
    }
)

#: Aggregate cues are verbs in a multiword clause ("average salary in IT"),
#: not part of a column name. A one-word field called ``total`` remains valid.
_AGGREGATE_FIELD_CUES: Final[frozenset[str]] = frozenset(
    {
        "average",
        "avg",
        "mean",
        "median",
        "sum",
        "total",
        "count",
        "minimum",
        "maximum",
        "min",
        "max",
    }
)

#: Structural nouns that end a field phrase: ``"salary column is ..."`` names
#: the ``salary`` field, it does not name a field called ``salary column``.
_TRAILING_FIELD_NOUNS: Final[frozenset[str]] = frozenset(
    {
        "column",
        "columns",
        "field",
        "fields",
        "header",
        "headers",
        "value",
        "values",
    }
)

_FIELD_WORD = re.compile(r"[a-z][a-z0-9]*(?:'[a-z]+)?")
_WORD_AT: Final[re.Pattern[str]] = re.compile(r"[a-z0-9][a-z0-9'&./-]*")

_QUOTED_AT: Final[re.Pattern[str]] = re.compile(r"^(?P<quote>[\"'])(?P<body>[^\"']+)(?P=quote)")
_ISO_DATE_AT: Final[re.Pattern[str]] = re.compile(r"^\d{4}-\d{2}-\d{2}\b")
_NUMBER_AT: Final[re.Pattern[str]] = re.compile(
    r"""
    ^
    (?P<sign>[+-])?
    \s*(?P<currency>[$€£])?
    \s*
    (?P<number>\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?|\.\d+)
    \s*
    (?P<suffix>k|m|b|bn|thousand|million|billion)?
    \s*
    (?P<percent>%|percent|per\s+cent)?
    """,
    re.IGNORECASE | re.VERBOSE,
)

_COMPARISON_OPERATOR_SOURCE: Final[str] = "|".join(
    [pattern for pattern, _ in COMPARISON_PHRASES]
    + [
        r"greater\s+than\s+or\s+equal\s+to",
        r"less\s+than\s+or\s+equal\s+to",
        r">=",
        r"<=",
        r">",
        r"<",
    ]
)
_COMPARISON_AT: Final[re.Pattern[str]] = re.compile(
    rf"^\s*(?:(?:is|are|was|were)\s*)?(?P<not>not\s+)?(?P<op>{_COMPARISON_OPERATOR_SOURCE})\s*",
    re.IGNORECASE,
)
_NEQ_AT: Final[re.Pattern[str]] = re.compile(
    r"^\s*(?:(?:is|are|was|were)\s*)?(?:!=|<>|not\s+equal(?:s)?\s+to|"
    r"different\s+from|not\s+the\s+same\s+as)\s*",
    re.IGNORECASE,
)
_EQUALITY_AT: Final[re.Pattern[str]] = re.compile(
    r"^\s*(?:is|are|was|were|equals?|==|=)\s+(?P<not>not\s+)?",
    re.IGNORECASE,
)
_BETWEEN_AT: Final[re.Pattern[str]] = re.compile(
    r"^\s*(?:is|are|was|were)?\s*(?P<not>not\s+)?between\s+",
    re.IGNORECASE,
)
_MEMBERSHIP_AT: Final[re.Pattern[str]] = re.compile(
    r"^\s*(?:is|are|was|were)?\s*(?P<not>not\s+)?(?:in|one\s+of|any\s+of)\s+",
    re.IGNORECASE,
)

#: A value that references an aggregate is not a literal. "more than the
#: average salary" is carried by ``ModifierSpec.comparison`` instead.
_AGGREGATE_VALUE_AT: Final[re.Pattern[str]] = re.compile(
    r"^(?:the\s+)?(?:average|mean|total|sum|minimum|maximum|min|max)\b",
    re.IGNORECASE,
)

#: Postfix thresholds: "salary 50k or more", "salary >= 50000", "level 3+".
_POSTFIX_THRESHOLD_AT: Final[re.Pattern[str]] = re.compile(
    r"^\s*(?P<number>\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?|\.\d+)"
    r"\s*(?P<suffix>k|m|b|bn|thousand|million|billion)?"
    r"(?P<percent>%|percent)?(?P<plus>\+)?"
    r"(?:\s+(?:or|and)\s+(?P<direction>more|less|greater|fewer|above|below|over|under)\b)?",
    re.IGNORECASE,
)

#: Sheet references such as "salary in the Employees sheet" are not
#: membership filters.
_SHEET_TAIL_AT: Final[re.Pattern[str]] = re.compile(
    r"^\s+(?:sheet|worksheet|tab)\b", re.IGNORECASE
)

#: A bare threshold without a column: "employees making 50k or more".
_THRESHOLD_VALUE: Final[re.Pattern[str]] = re.compile(
    r"\b(?P<value>\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?|\.\d+)"
    r"\s*(?P<suffix>k|m|b|bn|thousand|million|billion)?"
    r"\s+(?:or|and)\s+(?P<direction>more|less|greater|fewer)\b",
    re.IGNORECASE,
)

#: A bare comparison value without a column: "not earning more than 50000".
_BARE_COMPARISON_VALUE: Final[re.Pattern[str]] = re.compile(
    r"\b(?:more|greater|higher|less|fewer|lower)\s+than\s+"
    r"(?P<value>\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?|\.\d+)"
    r"\s*(?P<suffix>k|m|b|bn|thousand|million|billion)?\b",
    re.IGNORECASE,
)

#: Missing-value phrases have no null operator in the Phase 1 vocabulary.
#: They are preserved as field evidence plus an explicit warning.
_MISSING_VALUE: Final[re.Pattern[str]] = re.compile(
    r"\b(?:with|having|have|has|had)\s+(?P<cue>no)\s+(?:a\s+|an\s+)?"
    r"(?!(?:grand|row|column|totals?)\b)(?P<field>[a-z][a-z0-9_]*)"
    r"|\b(?:employees?|rows?|records?|customers?|products?|items?|people|"
    r"staff|entries?)\s+(?P<cue2>without)\s+(?:a\s+|an\s+)?"
    r"(?!(?:grand|row|column|totals?)\b)(?P<field2>[a-z][a-z0-9_]*)",
    re.IGNORECASE,
)

#: A restrictive clause with no column: "employees who are not in Sales".
_RESTRICTIVE_VALUE_ONLY: Final[re.Pattern[str]] = re.compile(
    r"\b(?:who|that|which)\s+(?:is|are|was|were)\s+"
    r"(?P<cue>not\s+in|in|not\s+one\s+of|one\s+of)\s+(?P<values>.+)$",
    re.IGNORECASE,
)

_CLAUSE_MARKERS: Final[re.Pattern[str]] = re.compile(
    r"\b(?:where|having|whose|that|who|which|with)\b",
    re.IGNORECASE,
)
_EXPRESSION_NEGATION_PREFIX: Final[re.Pattern[str]] = re.compile(
    r"\b(?:"
    r"(?:do|does|did|will|would|should|could|must|can)\s+not\s+"
    r"(?:show|include|list|return|display|select|get|find)"
    r"|never\s+(?:show|include|list|return|display|select|get|find)"
    r"|no\s+(?:rows?|records?|employees?|customers?|products?|items?|"
    r"entries?|people|data)"
    r"|none\s+of\s+the\s+(?:rows?|records?|employees?|customers?|products?|"
    r"items?|entries?|people|data)"
    r"|(?:excluding|except(?:\s+for)?|without)\s+(?:any\s+)?"
    r"(?:rows?|records?|employees?|customers?|products?|items?|entries?|"
    r"people|data)"
    r")\b.*\b(?:where|with|having|that|who|which|in)\b",
    re.IGNORECASE,
)

_VALUE_ONLY_CUE: Final[re.Pattern[str]] = re.compile(
    r"(?P<row>rows?|records?|employees?|customers?|products?|items?|entries?|"
    r"people|staff|data)\s+"
    r"(?P<cue>not\s+in|in|excluding|except(?:\s+for)?|without|other\s+than|"
    r"apart\s+from|aside\s+from)\s+(?P<values>.+)$",
    re.IGNORECASE,
)
_NEITHER_VALUES: Final[re.Pattern[str]] = re.compile(
    r"\bneither\s+(?P<left>.+?)\s+nor\s+(?P<right>.+)$",
    re.IGNORECASE,
)
_TRAILING_EXCLUSION: Final[re.Pattern[str]] = re.compile(
    r"\b(?:excluding|except(?:\s+for)?|without|other\s+than|apart\s+from|"
    r"aside\s+from)\s+(?P<values>.+)$",
    re.IGNORECASE,
)


@dataclass(frozen=True)
class ConditionParseResult:
    """Conditions plus unresolved evidence and diagnostics."""

    conditions: tuple[ConditionSpec, ...] = ()
    condition_group: ConditionGroup | None = None
    field_entities: tuple[DetectedEntity, ...] = ()
    value_entities: tuple[DetectedEntity, ...] = ()
    warnings: tuple[str, ...] = ()
    parsed_spans: tuple[tuple[int, int], ...] = ()
    negated_expression: bool = False

    @property
    def has_conditions(self) -> bool:
        return bool(self.conditions or self.condition_group)

    @property
    def all_conditions(self) -> tuple[ConditionSpec, ...]:
        if self.conditions:
            return self.conditions
        output: list[ConditionSpec] = []
        if self.condition_group is not None:
            _collect_leaves(self.condition_group, output)
        return tuple(output)


@dataclass(frozen=True)
class _FieldMatch:
    name: str
    start: int
    end: int
    operator_start: int


@dataclass(frozen=True)
class _OperatorMatch:
    operator: ComparisonOperator
    negated: bool
    start: int
    end: int


@dataclass(frozen=True)
class _PostfixThreshold:
    """A threshold written after the field: ``"50k or more"``."""

    operator: ComparisonOperator
    value: "_ValueMatch"
    end: int


@dataclass(frozen=True)
class _ValueMatch:
    raw: str
    start: int
    end: int
    value: object


@dataclass(frozen=True)
class _PredicateMatch:
    node: ConditionSpec
    field_entity: DetectedEntity
    value_entities: tuple[DetectedEntity, ...]
    start: int
    end: int


@dataclass
class _ParseState:
    warnings: list[str] = field(default_factory=list)
    field_entities: list[DetectedEntity] = field(default_factory=list)
    value_entities: list[DetectedEntity] = field(default_factory=list)
    parsed_spans: list[tuple[int, int]] = field(default_factory=list)


def _collect_leaves(node: ConditionNode, output: list[ConditionSpec]) -> None:
    if isinstance(node, ConditionSpec):
        output.append(node)
        return
    for child in node.conditions:
        _collect_leaves(child, output)


def _clean_field(raw: str) -> str | None:
    text = " ".join(raw.replace("_", " ").split())
    if not text:
        return None

    quoted = text.strip("\"'")
    if quoted != text:
        return quoted or None

    words = text.split()
    while words and words[0] in _FIELD_FILLERS:
        words.pop(0)
    while words and (
        words[-1] in _FIELD_FILLERS or words[-1] in _TRAILING_FIELD_NOUNS
    ):
        words.pop()
    if not words:
        return None
    if len(words) > 6:
        words = words[:6]
    if any(word in _INVALID_FIELD_WORDS for word in words):
        return None
    if len(words) > 1 and any(word in _AGGREGATE_FIELD_CUES for word in words):
        return None
    if len(words) == 1 and words[0] in _ROW_NOUNS:
        return None
    return " ".join(words)


def _original_entity(
    preprocessed: PreprocessedQuery,
    *,
    kind: EntityKind,
    start: int,
    end: int,
    value: object,
    confidence: float = 1.0,
) -> DetectedEntity:
    raw_text = preprocessed.original_text(start, end)
    if not raw_text:
        raw_text = preprocessed.normalized[start:end]
    return DetectedEntity(
        kind=kind,
        raw_text=raw_text,
        value=value,  # type: ignore[arg-type]
        confidence=confidence,
        source=EntitySource.RULE,
        span_start=start,
        span_end=end,
    )


def _invert_operator(operator: ComparisonOperator) -> ComparisonOperator:
    mapping = {
        ComparisonOperator.EQ: ComparisonOperator.NEQ,
        ComparisonOperator.NEQ: ComparisonOperator.EQ,
        ComparisonOperator.GT: ComparisonOperator.LTE,
        ComparisonOperator.GTE: ComparisonOperator.LT,
        ComparisonOperator.LT: ComparisonOperator.GTE,
        ComparisonOperator.LTE: ComparisonOperator.GT,
        ComparisonOperator.IN: ComparisonOperator.NOT_IN,
        ComparisonOperator.NOT_IN: ComparisonOperator.IN,
    }
    if operator is ComparisonOperator.BETWEEN:
        raise ValueError("between is negated with the predicate flag, not an operator swap")
    return mapping[operator]


def _negate_node(node: ConditionNode) -> ConditionNode:
    if isinstance(node, ConditionSpec):
        if node.operator is ComparisonOperator.BETWEEN:
            return node.model_copy(
                update={
                    "negated": not node.negated,
                    "negation_scope": (
                        None if node.negated else NegationScope.PREDICATE
                    ),
                }
            )
        inverted = _invert_operator(node.operator)
        if inverted in (ComparisonOperator.IN, ComparisonOperator.NOT_IN):
            return node.model_copy(update={"operator": inverted})
        return node.model_copy(update={"operator": inverted})
    return node.model_copy(
        update={
            "negated": not node.negated,
            "negation_scope": None if node.negated else NegationScope.PREDICATE,
        }
    )


def _and_nodes(left: ConditionNode, right: ConditionNode) -> ConditionGroup:
    children: list[ConditionNode] = []
    if (
        isinstance(left, ConditionGroup)
        and left.operator is LogicalOperator.AND
        and not left.negated
    ):
        children.extend(left.conditions)
    else:
        children.append(left)
    if (
        isinstance(right, ConditionGroup)
        and right.operator is LogicalOperator.AND
        and not right.negated
    ):
        children.extend(right.conditions)
    else:
        children.append(right)
    return ConditionGroup(operator=LogicalOperator.AND, conditions=tuple(children))


def _or_nodes(left: ConditionNode, right: ConditionNode) -> ConditionGroup:
    children: list[ConditionNode] = []
    if (
        isinstance(left, ConditionGroup)
        and left.operator is LogicalOperator.OR
        and not left.negated
    ):
        children.extend(left.conditions)
    else:
        children.append(left)
    if (
        isinstance(right, ConditionGroup)
        and right.operator is LogicalOperator.OR
        and not right.negated
    ):
        children.extend(right.conditions)
    else:
        children.append(right)
    return ConditionGroup(operator=LogicalOperator.OR, conditions=tuple(children))


class _ConditionParser:
    def __init__(
        self,
        preprocessed: PreprocessedQuery,
        negation: NegationAnalysis,
        *,
        max_depth: int = DEFAULT_MAX_PARSE_DEPTH,
    ) -> None:
        self.preprocessed = preprocessed
        self.text = preprocessed.normalized
        self.negation = negation
        self.state = _ParseState()
        self.max_depth = max_depth
        self._depth = 0

    @contextmanager
    def _depth_guard(self) -> Iterator[None]:
        """Reject pathological recursion before Python raises ``RecursionError``."""

        self._depth += 1
        attempted = self._depth
        if attempted > self.max_depth:
            self._depth -= 1
            raise QueryTooComplexError(
                "query filter expression exceeds the safe parsing depth",
                details={
                    "kind": "parse-depth",
                    "limit": self.max_depth,
                    "depth": attempted,
                },
            )
        try:
            yield
        finally:
            self._depth -= 1

    # ------------------------------------------------------------------
    # Entry points
    # ------------------------------------------------------------------

    def parse(self) -> ConditionParseResult:
        start = self._find_clause_start()
        node: ConditionNode | None = None
        end = start
        if start is not None:
            node, end = self._parse_expression(start)

        if node is None:
            # Try from the beginning with filler stripping as a fallback.
            node, end = self._parse_expression(0)

        if node is not None:
            prefix = self.text[:start] if start is not None and start > 0 else ""
            if _EXPRESSION_NEGATION_PREFIX.search(prefix):
                was_group = isinstance(node, ConditionGroup)
                node = _negate_node(node)
                if was_group:
                    reason = (
                        "negated-filter-expression: the whole filter expression "
                        "is negated; the condition group records the negation."
                    )
                else:
                    reason = (
                        "negated-filter-expression: the whole filter expression "
                        "is negated; the operator was inverted."
                    )
                self.state.warnings.append(reason)

            node = self._parse_trailing_exclusion(node, end)

        value_entities, value_warnings = self._extract_value_only_filters(node)
        for entity in value_entities:
            if entity.kind is EntityKind.COLUMN:
                self.state.field_entities.append(entity)
            else:
                self.state.value_entities.append(entity)
        self.state.warnings.extend(value_warnings)

        if node is None:
            return ConditionParseResult(
                field_entities=tuple(self.state.field_entities),
                value_entities=tuple(self.state.value_entities),
                warnings=_dedupe(self.state.warnings),
                parsed_spans=tuple(self.state.parsed_spans),
                negated_expression=bool(self.state.value_entities)
                and any(
                    marker.scope in (NegationScope.VALUE, NegationScope.PREDICATE)
                    for marker in self.negation.markers
                ),
            )

        conditions, group = _simplify(node)
        return ConditionParseResult(
            conditions=conditions,
            condition_group=group,
            field_entities=tuple(self.state.field_entities),
            value_entities=tuple(self.state.value_entities),
            warnings=_dedupe(self.state.warnings),
            parsed_spans=tuple(self.state.parsed_spans),
            negated_expression=False,
        )

    def _find_clause_start(self) -> int | None:
        for marker in _CLAUSE_MARKERS.finditer(self.text):
            candidate = marker.end()
            if self._peek_predicate(candidate) is not None:
                return candidate
        return None

    # ------------------------------------------------------------------
    # Grammar: expression -> term (OR term)* ; term -> factor (AND factor)*
    # ------------------------------------------------------------------

    def _parse_expression(self, pos: int) -> tuple[ConditionNode | None, int]:
        with self._depth_guard():
            left, pos = self._parse_term(pos)
            if left is None:
                return None, pos

            while True:
                after_connector = self._consume_connector(pos, {"or", "nor"})
                if after_connector is None:
                    break
                right, new_pos = self._parse_term(after_connector)
                if right is None:
                    break
                left = _or_nodes(left, right)
                pos = new_pos
            return left, pos

    def _parse_term(self, pos: int) -> tuple[ConditionNode | None, int]:
        left, pos = self._parse_factor(pos)
        if left is None:
            return None, pos

        while True:
            connector_pos = self._consume_connector(pos, {"and", ","})
            if connector_pos is None:
                break
            right, new_pos = self._parse_factor(connector_pos)
            if right is None:
                break
            left = _and_nodes(left, right)
            pos = new_pos
        return left, pos

    def _parse_factor(self, pos: int) -> tuple[ConditionNode | None, int]:
        with self._depth_guard():
            pos = self._skip_whitespace(pos)
            if pos >= len(self.text):
                return None, pos

            not_group = re.match(r"not\s*\(", self.text[pos:])
            if not_group is not None:
                inner_start = pos + not_group.end()
                inner_end = self._matching_paren(inner_start - 1)
                if inner_end is None:
                    return None, pos
                inner, _ = self._parse_expression(inner_start)
                if inner is None:
                    return None, pos
                return _negate_node(inner), inner_end + 1

            if self.text[pos] == "(":
                inner_end = self._matching_paren(pos)
                if inner_end is None:
                    return None, pos
                inner, _ = self._parse_expression(pos + 1)
                if inner is None:
                    return None, pos
                return inner, inner_end + 1

            neither = re.match(r"neither\s+", self.text[pos:])
            if neither is not None:
                result = self._parse_neither(pos)
                if result is not None:
                    return result

            not_predicate = re.match(r"not\s+(?!only\b)", self.text[pos:])
            if not_predicate is not None:
                inner, new_pos = self._parse_factor(pos + not_predicate.end())
                if inner is not None:
                    return _negate_node(inner), new_pos
                return None, pos

            predicate = self._match_predicate(pos)
            if predicate is None:
                return None, pos
            return predicate.node, predicate.end

    def _parse_neither(self, pos: int) -> tuple[ConditionNode | None, int] | None:
        nor_match = re.search(r"\s+nor\s+", self.text[pos:])
        if nor_match is None:
            return None
        left_start = pos + len("neither ")
        left_end = pos + nor_match.start()
        right_start = pos + nor_match.end()

        left, _ = self._parse_factor(left_start)
        if left is None:
            return None
        right, right_end = self._parse_factor(right_start)
        if right is None:
            return None

        combined = _or_nodes(left, right)
        return _negate_node(combined), right_end

    # ------------------------------------------------------------------
    # Predicate parsing
    # ------------------------------------------------------------------

    def _match_predicate(
        self,
        pos: int,
        *,
        allow_continuation: bool = True,
    ) -> _PredicateMatch | None:
        with self._depth_guard():
            return self._match_predicate_unguarded(
                pos, allow_continuation=allow_continuation
            )

    def _match_predicate_unguarded(
        self,
        pos: int,
        *,
        allow_continuation: bool = True,
    ) -> _PredicateMatch | None:
        field_match = self._match_field(pos)
        if field_match is None:
            return None

        operator_match = self._match_operator(field_match.operator_start)
        if operator_match is None:
            postfix = self._match_postfix_threshold(field_match.operator_start)
            if postfix is None:
                return None
            return self._build_predicate(
                field_match,
                operator=postfix.operator,
                negated=False,
                value_matches=(postfix.value,),
                end=postfix.end,
            )

        operator = operator_match.operator
        negated = operator_match.negated
        if operator is ComparisonOperator.BETWEEN:
            lower = self._match_value(operator_match.end)
            if lower is None:
                return None
            between_and = re.match(r"\s*(?:and|to)\s+", self.text[lower.end :])
            if between_and is None:
                return None
            upper = self._match_value(lower.end + between_and.end())
            if upper is None:
                return None
            value_matches = (lower, upper)
            end = upper.end
        else:
            value_matches: tuple[_ValueMatch, ...]
            membership_list = (
                self._match_membership_list(operator_match.end)
                if operator is ComparisonOperator.IN
                else None
            )
            neither_membership = False
            if membership_list is not None:
                value_matches, end = membership_list
            else:
                neither = re.match(
                    r"\s*neither\s+", self.text[operator_match.end :]
                )
                if (
                    operator is ComparisonOperator.EQ
                    and not negated
                    and neither is not None
                ):
                    left_start = operator_match.end + neither.end()
                    nor_match = re.search(r"\s+nor\s+", self.text[left_start:])
                    if nor_match is not None:
                        left = self._match_value(left_start)
                        right = (
                            self._match_value(left_start + nor_match.end())
                            if left is not None
                            else None
                        )
                        if left is not None and right is not None:
                            value_matches = (left, right)
                            end = right.end
                            operator = ComparisonOperator.NOT_IN
                            neither_membership = True
                if not neither_membership and membership_list is None:
                    first_value = self._match_value(operator_match.end)
                    if first_value is None:
                        return None
                    value_matches, end = (
                        self._consume_value_continuation(
                            operator_match.end, first_value
                        )
                        if allow_continuation
                        else ((first_value,), first_value.end)
                    )

            if (
                operator in (ComparisonOperator.IN, ComparisonOperator.NOT_IN)
                and _SHEET_TAIL_AT.match(self.text[end:]) is not None
            ):
                # "salary in the Employees sheet" names a worksheet, not a
                # membership test.
                return None

        if negated:
            if operator is ComparisonOperator.BETWEEN:
                pass
            else:
                operator = _invert_operator(operator)

        if (
            operator in (ComparisonOperator.EQ, ComparisonOperator.NEQ)
            and len(value_matches) > 1
        ):
            operator = (
                ComparisonOperator.IN
                if operator is ComparisonOperator.EQ
                else ComparisonOperator.NOT_IN
            )

        return self._build_predicate(
            field_match,
            operator=operator,
            negated=negated,
            value_matches=value_matches,
            end=end,
        )

    def _build_predicate(
        self,
        field_match: _FieldMatch,
        *,
        operator: ComparisonOperator,
        negated: bool,
        value_matches: tuple[_ValueMatch, ...],
        end: int,
    ) -> _PredicateMatch:
        field_start = field_match.start
        field_end = field_match.end
        field_entity = _original_entity(
            self.preprocessed,
            kind=EntityKind.COLUMN,
            start=field_start,
            end=field_end,
            value=field_match.name,
            confidence=0.95,
        )

        value_entities = tuple(
            _original_entity(
                self.preprocessed,
                kind=(
                    EntityKind.NUMBER
                    if isinstance(item.value, (int, float))
                    and not isinstance(item.value, bool)
                    else EntityKind.VALUE
                ),
                start=item.start,
                end=item.end,
                value=item.value,
            )
            for item in value_matches
        )

        if operator is ComparisonOperator.BETWEEN:
            condition = ConditionSpec(
                field=field_entity,
                operator=ComparisonOperator.BETWEEN,
                value=value_matches[0].value,  # type: ignore[arg-type]
                upper_value=value_matches[1].value,  # type: ignore[arg-type]
                negated=negated,
                negation_scope=NegationScope.PREDICATE if negated else None,
            )
        elif operator in (ComparisonOperator.IN, ComparisonOperator.NOT_IN):
            condition = ConditionSpec(
                field=field_entity,
                operator=operator,
                values=tuple(item.value for item in value_matches),  # type: ignore[arg-type]
            )
        else:
            condition = ConditionSpec(
                field=field_entity,
                operator=operator,
                value=value_matches[0].value,  # type: ignore[arg-type]
            )

        self.state.field_entities.append(field_entity)
        self.state.value_entities.extend(value_entities)
        self.state.parsed_spans.append((field_start, end))
        return _PredicateMatch(
            node=condition,
            field_entity=field_entity,
            value_entities=value_entities,
            start=field_start,
            end=end,
        )

    def _match_postfix_threshold(self, pos: int) -> _PostfixThreshold | None:
        """Parse ``"50k or more"`` / ``"50000+"`` after a field name."""

        match = _POSTFIX_THRESHOLD_AT.match(self.text[pos:])
        if match is None:
            return None
        plus = match.group("plus") is not None
        direction = (match.group("direction") or "").casefold()
        if not plus and not direction:
            return None
        number_end = match.end("number")
        if match.group("suffix"):
            number_end = match.end("suffix")
        if match.group("percent"):
            number_end = match.end("percent")
        raw_number = self.text[pos : pos + number_end].strip()
        value_start = pos + match.start("number")
        value_end = pos + number_end
        operator = (
            ComparisonOperator.LTE
            if direction in {"less", "fewer", "below", "under"}
            else ComparisonOperator.GTE
        )
        return _PostfixThreshold(
            operator=operator,
            value=_ValueMatch(
                raw=self.preprocessed.original_text(value_start, value_end),
                start=value_start,
                end=value_end,
                value=parse_scalar(raw_number),
            ),
            end=pos + match.end(),
        )

    def _match_membership_list(
        self,
        pos: int,
    ) -> tuple[tuple[_ValueMatch, ...], int] | None:
        """Parse a parenthesised membership list: ``(IT, HR)``."""

        pos = self._skip_whitespace(pos)
        if pos >= len(self.text) or self.text[pos] != "(":
            return None
        close = self._matching_paren(pos)
        if close is None:
            return None

        values: list[_ValueMatch] = []
        cursor = pos + 1
        while cursor < close:
            value = self._match_value(cursor)
            if value is None:
                break
            if value.end > close:
                break
            values.append(value)
            separator = re.match(
                r"\s*(?:,|;|\b(?:and|or|nor)\b)\s*",
                self.text[value.end : close],
            )
            if separator is None:
                break
            cursor = value.end + separator.end()
        if not values:
            return None
        return tuple(values), close + 1

    def _match_field(self, pos: int) -> _FieldMatch | None:
        pos = self._skip_whitespace(pos)
        if pos >= len(self.text):
            return None

        words: list[tuple[str, int, int]] = []
        cursor = pos
        for _ in range(7):
            match = _WORD_AT.match(self.text, cursor)
            if match is None:
                break
            words.append((match.group(0), match.start(), match.end()))
            cursor = match.end()
            whitespace = re.match(r"\s+", self.text[cursor:])
            if whitespace is None:
                break
            cursor += whitespace.end()

        if not words:
            return None

        for count in range(len(words), 0, -1):
            field_start = words[0][1]
            field_end = words[count - 1][2]
            raw_field = self.text[field_start:field_end]
            cleaned = _clean_field(raw_field)
            if cleaned is None:
                continue
            operator_start = field_end
            if (
                self._match_operator(operator_start) is None
                and self._match_postfix_threshold(operator_start) is None
            ):
                continue

            # Trim the visible span to the cleaned suffix, not any filler that
            # preceded it. "employees with salary" reports the span of
            # "salary" while the operator position stays after the full phrase.
            cleaned_start = field_start
            if cleaned.casefold() != raw_field.casefold():
                relative = raw_field.casefold().rfind(cleaned.casefold())
                if relative >= 0:
                    cleaned_start = field_start + relative
                    field_end = cleaned_start + len(cleaned)
            gap = self.text[field_end:operator_start].strip()
            if gap and any(word not in _FIELD_FILLERS for word in gap.split()):
                # The operator must follow the cleaned field directly, apart
                # from harmless fillers. Otherwise unrelated clause text was
                # silently discarded to make a fabricated field fit.
                continue
            return _FieldMatch(
                name=cleaned,
                start=cleaned_start,
                end=field_end,
                operator_start=operator_start,
            )
        return None

    def _match_operator(self, pos: int) -> _OperatorMatch | None:
        pos = self._skip_whitespace(pos)
        rest = self.text[pos:]

        between = _BETWEEN_AT.match(rest)
        if between is not None:
            return _OperatorMatch(
                operator=ComparisonOperator.BETWEEN,
                negated=bool(between.group("not")),
                start=pos,
                end=pos + between.end(),
            )

        membership = _MEMBERSHIP_AT.match(rest)
        if membership is not None:
            return _OperatorMatch(
                operator=ComparisonOperator.IN,
                negated=bool(membership.group("not")),
                start=pos,
                end=pos + membership.end(),
            )

        comparison = _COMPARISON_AT.match(rest)
        if comparison is not None:
            phrase = comparison.group("op")
            operator = comparison_operator(phrase)
            if operator is None:
                operator = {
                    ">=": ComparisonOperator.GTE,
                    "<=": ComparisonOperator.LTE,
                    ">": ComparisonOperator.GT,
                    "<": ComparisonOperator.LT,
                }.get(phrase)
            if operator is None:
                return None
            return _OperatorMatch(
                operator=operator,
                negated=bool(comparison.group("not")),
                start=pos,
                end=pos + comparison.end(),
            )

        neq = _NEQ_AT.match(rest)
        if neq is not None:
            return _OperatorMatch(
                operator=ComparisonOperator.NEQ,
                negated=False,
                start=pos,
                end=pos + neq.end(),
            )

        equality = _EQUALITY_AT.match(rest)
        if equality is not None:
            return _OperatorMatch(
                operator=ComparisonOperator.EQ,
                negated=bool(equality.group("not")),
                start=pos,
                end=pos + equality.end(),
            )

        return None

    def _match_value(self, pos: int) -> _ValueMatch | None:
        pos = self._skip_whitespace(pos)
        rest = self.text[pos:]
        if not rest:
            return None

        quoted = _QUOTED_AT.match(rest)
        if quoted is not None:
            end = pos + quoted.end()
            original = self.preprocessed.original_text(pos, end)
            body = original[1:-1] if len(original) >= 2 else quoted.group("body")
            return _ValueMatch(
                raw=original,
                start=pos,
                end=end,
                value=body,
            )

        if _AGGREGATE_VALUE_AT.match(rest) is not None:
            # "more than the average salary" is an aggregate reference, not a
            # literal value. It is carried by ModifierSpec.comparison.
            return None

        iso_date = _ISO_DATE_AT.match(rest)
        if iso_date is not None:
            raw = iso_date.group(0)
            return _ValueMatch(
                raw=raw,
                start=pos,
                end=pos + iso_date.end(),
                value=parse_scalar(raw),
            )

        number = _NUMBER_AT.match(rest)
        if number is not None:
            raw = number.group(0).rstrip()
            end = pos + len(raw)
            original_raw = self.preprocessed.original_text(pos, end)
            return _ValueMatch(
                raw=original_raw,
                start=pos,
                end=end,
                value=parse_scalar(original_raw),
            )

        words: list[tuple[str, int, int]] = []
        cursor = pos
        for _ in range(4):
            match = _WORD_AT.match(self.text, cursor)
            if match is None:
                break
            word = match.group(0)
            token = word.strip(".,;:!?")
            if token in _VALUE_TRAILING_WORDS or token in {
                "and",
                "or",
                "nor",
                "but",
                "where",
                "with",
                "having",
                "that",
                "who",
                "which",
                "is",
                "are",
                "was",
                "were",
                "equals",
                "equal",
                "not",
                "in",
                "over",
                "under",
                "above",
                "below",
                "between",
                "greater",
                "less",
                "more",
                "fewer",
                "than",
                "ascending",
                "descending",
                "asc",
                "desc",
                "sheet",
                "sheets",
                "worksheet",
                "worksheets",
                "tab",
                "tabs",
                "workbook",
                "excluding",
                "exclude",
                "excluded",
                "except",
                "excepting",
                "without",
                "other",
                "apart",
                "aside",
            }:
                break
            words.append((word, match.start(), match.end()))
            cursor = match.end()
            whitespace = re.match(r"\s+", self.text[cursor:])
            if whitespace is None:
                break
            cursor += whitespace.end()

        if not words:
            return None

        while (
            len(words) > 1
            and words[0][0].strip(".,;:!?") in _VALUE_LEADING_ARTICLES
        ):
            words.pop(0)

        end = words[-1][2]
        start = words[0][1]
        original_raw = self.preprocessed.original_text(start, end)
        return _ValueMatch(
            raw=original_raw,
            start=start,
            end=end,
            value=parse_scalar(original_raw),
        )

    def _consume_value_continuation(
        self,
        first_start: int,
        first: _ValueMatch,
    ) -> tuple[tuple[_ValueMatch, ...], int]:
        values = [first]
        pos = first.end
        while True:
            separator = re.match(r"\s*(?:,|\b(?:and|or|nor)\b)\s*", self.text[pos:])
            if separator is None:
                break
            candidate_pos = pos + separator.end()
            if self._peek_predicate(candidate_pos) is not None:
                break
            value = self._match_value(candidate_pos)
            if value is None:
                break
            values.append(value)
            pos = value.end
        return tuple(values), pos

    def _peek_predicate(self, pos: int) -> _PredicateMatch | None:
        """Look ahead for one predicate without recording evidence.

        Value continuation is deliberately disabled here. Otherwise a long
        ``field is value and field is value ...`` chain would make every lookahead
        parse the remainder of the query and exhaust the Python stack.
        """

        saved = self.state
        self.state = _ParseState()
        try:
            return self._match_predicate(
                self._skip_whitespace(pos), allow_continuation=False
            )
        finally:
            self.state = saved

    # ------------------------------------------------------------------
    # Trailing and value-only evidence
    # ------------------------------------------------------------------

    def _parse_trailing_exclusion(
        self,
        node: ConditionNode,
        end: int,
    ) -> ConditionNode:
        match = _TRAILING_EXCLUSION.search(self.text, pos=end)
        if match is None:
            return node

        values_text = strip_value_punctuation(
            self.preprocessed.original_text(
                match.start("values"), match.end("values")
            )
        )
        if not values_text:
            return node
        raw_values = split_value_list(values_text)
        if not raw_values:
            return node

        values = tuple(parse_scalar(item) for item in raw_values)
        leaves: list[ConditionSpec] = []
        _collect_leaves(node, leaves)
        if not leaves:
            return node

        field_names = {
            leaf.field.raw_text.casefold().strip() for leaf in leaves
        }
        if len(field_names) == 1:
            condition = ConditionSpec(
                field=leaves[-1].field,
                operator=ComparisonOperator.NOT_IN,
                values=values,
            )
            return _and_nodes(node, condition)

        # More than one field is in scope, so the exclusion target is genuinely
        # ambiguous. Preserve the values as evidence instead of guessing.
        value_matches, _ = self._consume_raw_values(
            match.start("values"), match.group("values")
        )
        self.state.value_entities.extend(
            _original_entity(
                self.preprocessed,
                kind=EntityKind.VALUE,
                start=value.start,
                end=value.end,
                value=value.value,
            )
            for value in value_matches
        )
        self.state.warnings.append(
            "ambiguous-exclusion-field: the exclusion does not name which "
            f"column it applies to ({', '.join(sorted(field_names))}); "
            "clarification is required."
        )
        return node

    def _extract_value_only_filters(
        self,
        parsed: ConditionNode | None,
    ) -> tuple[tuple[DetectedEntity, ...], tuple[str, ...]]:
        entities: list[DetectedEntity] = []
        warnings: list[str] = []

        occupied = list(self.state.parsed_spans)
        if parsed is not None:
            occupied.extend(_node_spans(parsed))

        # Missing-value phrases are more specific than the generic value-only
        # cue, so reserve their spans first. Otherwise "without a manager"
        # would be recorded as the literal value "a manager".
        missing_value_matches = [
            match
            for match in _MISSING_VALUE.finditer(self.text)
            if not _overlaps_any(match.start(), match.end(), occupied)
        ]
        occupied.extend(
            (match.start(), match.end()) for match in missing_value_matches
        )

        for match in _VALUE_ONLY_CUE.finditer(self.text):
            if _overlaps_any(match.start(), match.end(), occupied):
                continue
            row = match.group("row")
            cue = match.group("cue")
            values_text = match.group("values")
            value_start = match.start("values")
            values, consumed_end = self._consume_raw_values(value_start, values_text)
            if not values:
                continue
            for value in values:
                entities.append(
                    _original_entity(
                        self.preprocessed,
                        kind=EntityKind.VALUE,
                        start=value.start,
                        end=value.end,
                        value=value.value,
                    )
                )
            self.state.parsed_spans.append((match.start(), consumed_end))
            warnings.append(
                "unresolved-filter-field: "
                f"'{cue}' applies to {row} but no column is named; "
                "workbook-aware resolution must choose the field."
            )

        for match in _THRESHOLD_VALUE.finditer(self.text):
            if _overlaps_any(match.start(), match.end(), occupied):
                continue
            value = self._match_value(match.start("value"))
            if value is None:
                continue
            entities.append(
                _original_entity(
                    self.preprocessed,
                    kind=(
                        EntityKind.NUMBER
                        if isinstance(value.value, (int, float))
                        and not isinstance(value.value, bool)
                        else EntityKind.VALUE
                    ),
                    start=value.start,
                    end=value.end,
                    value=value.value,
                )
            )
            self.state.parsed_spans.append((match.start(), match.end()))
            warnings.append(
                "unresolved-filter-field: the threshold does not name a "
                "column; workbook-aware resolution must choose the field."
            )

        for match in _BARE_COMPARISON_VALUE.finditer(self.text):
            if _overlaps_any(match.start(), match.end(), self.state.parsed_spans):
                continue
            value = self._match_value(match.start("value"))
            if value is None:
                continue
            entities.append(
                _original_entity(
                    self.preprocessed,
                    kind=(
                        EntityKind.NUMBER
                        if isinstance(value.value, (int, float))
                        and not isinstance(value.value, bool)
                        else EntityKind.VALUE
                    ),
                    start=value.start,
                    end=value.end,
                    value=value.value,
                )
            )
            self.state.parsed_spans.append((match.start(), match.end()))
            warnings.append(
                "unresolved-filter-field: the comparison does not name a "
                "column; workbook-aware resolution must choose the field."
            )

        for match in missing_value_matches:
            field_text = match.group("field") or match.group("field2")
            field_start = (
                match.start("field")
                if match.group("field") is not None
                else match.start("field2")
            )
            field_end = field_start + len(field_text)
            cleaned = _clean_field(field_text)
            if cleaned is None:
                continue
            entities.append(
                _original_entity(
                    self.preprocessed,
                    kind=EntityKind.COLUMN,
                    start=field_start,
                    end=field_end,
                    value=cleaned,
                    confidence=0.85,
                )
            )
            self.state.parsed_spans.append((match.start(), match.end()))
            warnings.append(
                "missing-value-filter: the query tests whether a column is "
                "blank, but Phase 1 has no null operator; workbook-aware "
                "resolution must confirm the column and the missing-value "
                "convention."
            )

        for match in _RESTRICTIVE_VALUE_ONLY.finditer(self.text):
            if _overlaps_any(match.start(), match.end(), self.state.parsed_spans):
                continue
            values, consumed_end = self._consume_raw_values(
                match.start("values"), match.group("values")
            )
            if not values:
                continue
            for value in values:
                entities.append(
                    _original_entity(
                        self.preprocessed,
                        kind=EntityKind.VALUE,
                        start=value.start,
                        end=value.end,
                        value=value.value,
                    )
                )
            self.state.parsed_spans.append((match.start(), consumed_end))
            warnings.append(
                "unresolved-filter-field: the restrictive clause does not "
                "name a column; workbook-aware resolution must choose the "
                "field."
            )

        for match in _NEITHER_VALUES.finditer(self.text):
            if _overlaps_any(match.start(), match.end(), self.state.parsed_spans):
                continue
            left_start = match.start("left")
            right_start = match.start("right")
            left = self._match_value(left_start)
            right = self._match_value(right_start)
            if left is None or right is None:
                continue
            entities.append(
                _original_entity(
                    self.preprocessed,
                    kind=EntityKind.VALUE,
                    start=left.start,
                    end=left.end,
                    value=left.value,
                )
            )
            entities.append(
                _original_entity(
                    self.preprocessed,
                    kind=EntityKind.VALUE,
                    start=right.start,
                    end=right.end,
                    value=right.value,
                )
            )
            self.state.parsed_spans.append((match.start(), match.end()))
            warnings.append(
                "unresolved-filter-field: 'neither ... nor' has no column; "
                "workbook-aware resolution must choose the field."
            )

        return tuple(entities), _dedupe(warnings)

    def _consume_raw_values(
        self,
        start: int,
        text: str,
    ) -> tuple[tuple[_ValueMatch, ...], int]:
        values: list[_ValueMatch] = []
        cursor = start
        for _ in range(12):
            value = self._match_value(cursor)
            if value is None:
                break
            values.append(value)
            separator = re.match(r"\s*(?:,|\b(?:and|or|nor)\b)\s*", self.text[value.end :])
            if separator is None:
                return tuple(values), value.end
            candidate = value.end + separator.end()
            if self._peek_predicate(candidate) is not None:
                return tuple(values), value.end
            cursor = candidate
        if values:
            return tuple(values), values[-1].end
        return (), start

    def _matching_paren(self, open_pos: int) -> int | None:
        depth = 0
        for index in range(open_pos, len(self.text)):
            character = self.text[index]
            if character == "(":
                depth += 1
            elif character == ")":
                depth -= 1
                if depth == 0:
                    return index
        return None

    def _consume_connector(self, pos: int, connectors: set[str]) -> int | None:
        match = re.match(r"\s*(?:(?P<word>and|or|nor)|(?P<comma>,))\s*", self.text[pos:])
        if match is None:
            return None
        word = match.group("word")
        if word is not None and word not in connectors:
            return None
        if word is None and "," not in connectors:
            return None
        return pos + match.end()

    def _skip_whitespace(self, pos: int) -> int:
        while pos < len(self.text) and self.text[pos].isspace():
            pos += 1
        return pos


def _node_spans(node: ConditionNode) -> list[tuple[int, int]]:
    spans: list[tuple[int, int]] = []
    leaves: list[ConditionSpec] = []
    _collect_leaves(node, leaves)
    for leaf in leaves:
        if leaf.field.span_start is not None and leaf.field.span_end is not None:
            spans.append((leaf.field.span_start, leaf.field.span_end))
    return spans


def _overlaps_any(start: int, end: int, spans: list[tuple[int, int]]) -> bool:
    return any(start < other_end and other_start < end for other_start, other_end in spans)


def _simplify(
    node: ConditionNode,
) -> tuple[tuple[ConditionSpec, ...], ConditionGroup | None]:
    if isinstance(node, ConditionSpec):
        return (node,), None
    if len(node.conditions) == 1:
        return _simplify(node.conditions[0])
    if node.operator is LogicalOperator.AND and not node.negated and all(
        isinstance(child, ConditionSpec) for child in node.conditions
    ):
        return tuple(child for child in node.conditions if isinstance(child, ConditionSpec)), None
    return (), node


def _dedupe(values: list[str]) -> tuple[str, ...]:
    seen: set[str] = set()
    output: list[str] = []
    for value in values:
        if value in seen:
            continue
        seen.add(value)
        output.append(value)
    return tuple(output)


def parse_conditions(
    preprocessed: PreprocessedQuery,
    *,
    negation: NegationAnalysis | None = None,
    max_depth: int = DEFAULT_MAX_PARSE_DEPTH,
) -> ConditionParseResult:
    """Extract filter conditions and unresolved value evidence."""

    analysis = negation or detect_negation(preprocessed)
    return _ConditionParser(preprocessed, analysis, max_depth=max_depth).parse()
