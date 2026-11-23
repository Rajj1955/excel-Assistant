"""Negation-safe preprocessing tests.

The preprocessor is the layer that guarantees no negation or comparison cue is
silently discarded. These tests are deliberately about preservation and span
fidelity, not about interpretation.
"""

from __future__ import annotations

import pytest

from excel_assistant.errors import EmptyQueryError
from excel_assistant.nlu.preprocessing import PreprocessedQuery, preprocess_query

pytestmark = pytest.mark.unit


@pytest.mark.parametrize(
    ("query", "expected_words"),
    [
        ("do not show employees", ("not",)),
        ("employees with no manager", ("no",)),
        ("rows without a manager", ("without",)),
        ("employees excluding HR", ("excluding",)),
        ("all departments except Sales", ("except",)),
        ("neither IT nor HR", ("neither", "nor")),
        ("salary less than 50000", ("less", "than")),
        ("salary greater than 50000", ("greater", "than")),
        ("salary is not greater than 50000", ("not", "greater", "than")),
    ],
)
def test_negation_and_comparison_cues_are_never_removed(
    query: str,
    expected_words: tuple[str, ...],
) -> None:
    result = preprocess_query(query)

    for word in expected_words:
        assert word in result.token_texts
        assert word in result.normalized


@pytest.mark.parametrize(
    ("query", "expanded"),
    [
        ("don't show rows", "do not show rows"),
        ("isn't in Sales", "is not in sales"),
        ("aren't active", "are not active"),
        ("won't include blanks", "will not include blanks"),
        ("cannot be blank", "can not be blank"),
        ("didn't pass", "did not pass"),
    ],
)
def test_contraction_expansion_keeps_the_negation_word(
    query: str,
    expanded: str,
) -> None:
    result = preprocess_query(query)

    assert result.normalized == expanded
    assert "not" in result.token_texts

    not_token = next(token for token in result.tokens if token.text == "not")
    assert not_token.original_text == query.split()[0]


def test_typographic_characters_are_normalized() -> None:
    result = preprocess_query(
        "Employees \u2014 salary \u2265 50k and name \u2018Rishi\u2019"
    )

    assert "employees - salary >= 50k" in result.normalized
    assert "'rishi'" in result.normalized


def test_span_mapping_points_back_to_the_raw_query() -> None:
    query = "show salary where department is IT"
    result = preprocess_query(query)

    for token in result.tokens:
        span = result.original_span(token.start, token.end)
        assert span is not None
        assert query[span[0] : span[1]].casefold() == token.text.casefold()
        assert result.original_text(token.start, token.end).casefold() == (
            token.text.casefold()
        )


def test_unicode_symbol_span_maps_to_the_original_symbol() -> None:
    result = preprocess_query("salary \u2265 50k")
    operator = next(token for token in result.tokens if token.text == ">=")

    assert result.original_text(operator.start, operator.end) == "\u2265"


def test_punctuation_and_sentence_marks_are_preserved() -> None:
    result = preprocess_query("sort by salary, then by name.")

    assert "salary," in result.token_texts
    assert "name." in result.token_texts


def test_stopwords_are_preserved() -> None:
    result = preprocess_query("the total of the salary in the sheet")

    for word in ("the", "of", "in"):
        assert word in result.token_texts


def test_token_indexes_are_sequential() -> None:
    result = preprocess_query("show all employees by salary")

    assert [token.index for token in result.tokens] == list(
        range(len(result.tokens))
    )


def test_whitespace_is_collapsed() -> None:
    result = preprocess_query("  show \t employees \n by   salary  ")

    assert result.normalized == "show employees by salary"


def test_preprocessing_is_deterministic() -> None:
    first = preprocess_query("Don't show rows where salary \u2265 50k")
    second = preprocess_query("Don't show rows where salary \u2265 50k")

    assert isinstance(first, PreprocessedQuery)
    assert first == second


@pytest.mark.parametrize("query", ["", "   ", "\n\t "])
def test_empty_queries_raise(query: str) -> None:
    with pytest.raises(EmptyQueryError):
        preprocess_query(query)


@pytest.mark.parametrize("query", [None, 42, ["show employees"]])
def test_non_string_queries_raise(query: object) -> None:
    with pytest.raises(EmptyQueryError):
        preprocess_query(query)  # type: ignore[arg-type]


def test_out_of_range_spans_return_none() -> None:
    result = preprocess_query("show employees")

    assert result.original_span(-1, 1) is None
    assert result.original_span(0, len(result.normalized) + 5) is None
    assert result.original_span(3, 3) is None
    assert result.original_text(0, 0) == ""
