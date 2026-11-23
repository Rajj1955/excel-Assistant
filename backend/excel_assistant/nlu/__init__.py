"""Natural-language understanding.

Step 3 provides the negation-safe, rules-first front end:

* :func:`preprocess_query` normalizes text without ever deleting negation or
  comparison cues.
* :func:`detect_negation` records cue spans and scopes.
* :func:`parse_conditions` canonicalises predicates into the approved
  ``neq`` / ``not_in`` / negated-``between`` / negated-group forms.
* :func:`extract_entities` collects column, value, sheet and sort evidence.
* :func:`interpret_query` classifies intent and assembles an
  :class:`~excel_assistant.schemas.nlu.NLUResult`.

Semantic classification and confidence orchestration are intentionally absent;
they arrive in Steps 4 and 5.
"""

from __future__ import annotations

from excel_assistant.nlu.conditions import ConditionParseResult, parse_conditions
from excel_assistant.nlu.entities import EntityExtraction, extract_entities
from excel_assistant.nlu.negation import (
    COMPARISON_PHRASES,
    ComparisonPhrase,
    NegationAnalysis,
    NegationMarker,
    comparison_operator,
    detect_negation,
)
from excel_assistant.nlu.preprocessing import (
    PreprocessedQuery,
    Token,
    preprocess_query,
)
from excel_assistant.nlu.rules import (
    INTENT_RULES,
    IntentCandidate,
    IntentDecision,
    IntentRule,
    RuleEngine,
    RuleInterpretation,
    classify_intent,
    interpret_query,
)
from excel_assistant.nlu.values import (
    parse_number,
    parse_scalar,
    split_value_list,
    unquote,
)

__all__ = [
    "COMPARISON_PHRASES",
    "INTENT_RULES",
    "ComparisonPhrase",
    "ConditionParseResult",
    "EntityExtraction",
    "IntentCandidate",
    "IntentDecision",
    "IntentRule",
    "NegationAnalysis",
    "NegationMarker",
    "PreprocessedQuery",
    "RuleEngine",
    "RuleInterpretation",
    "Token",
    "classify_intent",
    "comparison_operator",
    "detect_negation",
    "extract_entities",
    "interpret_query",
    "parse_conditions",
    "parse_number",
    "parse_scalar",
    "preprocess_query",
    "split_value_list",
    "unquote",
]
