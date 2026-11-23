# Checkpoint C — Preprocessing and Rule Engine

**Scope.** Step 3: negation-safe preprocessing, negation detection with scope,
canonical condition parsing, entity/sort/superlative extraction and the
rules-first intent engine.

**Status.** Complete and approved. The final pre-Step-4 verification in §10
passed (26 additional cases). No workbook code was modified in this step; Step 2
remains locked. No semantic/ML classification, confidence gating, planning,
formula generation, execution or UI logic is included.

---

## 1. Implementation map

| File | Responsibility |
|---|---|
| `excel_assistant/nlu/preprocessing.py` | Case/typographic normalization, contraction expansion, tokenization, character-level raw-span map |
| `excel_assistant/nlu/values.py` | Scalar/number/date parsing, quoting and list splitting |
| `excel_assistant/nlu/negation.py` | Negation cue detection, scope classification, comparison-phrase table, double-inversion prevention |
| `excel_assistant/nlu/conditions.py` | Predicate grammar, AND/OR nesting, canonical negation, membership lists, postfix thresholds, unresolved-filter evidence |
| `excel_assistant/nlu/entities.py` | Column/value/sheet/number entities, sort and top-N extraction, superlatives, aggregate comparison, modifiers |
| `excel_assistant/nlu/rules.py` | Intent rule catalogue, dominance selection, `RuleEngine` and `interpret_query` |
| `excel_assistant/nlu/__init__.py` | Public NLU API |
| `excel_assistant/errors.py` | `NLUError`, `EmptyQueryError` |
| `tests/unit/test_nlu_preprocessing.py` | Cue preservation, contractions, spans, determinism |
| `tests/unit/test_nlu_negation.py` | Scope classification and comparison idioms |
| `tests/unit/test_nlu_conditions.py` | Canonical negation and predicate grammar |
| `tests/unit/test_nlu_rules.py` | Intent selection, composition, unsupported/future intents |
| `tests/integration/test_nlu_pipeline.py` | Full rules pipeline on natural business queries |

Public entry points:

```python
from excel_assistant.nlu import (
    detect_negation,
    extract_entities,
    interpret_query,
    parse_conditions,
    preprocess_query,
)
```

`interpret_query(query)` is the single-call path. It runs preprocessing →
negation analysis → condition parsing → intent classification → entity
extraction and returns a `RuleInterpretation` containing an `NLUResult` tagged
`NLULayer.RULES`, ranked intent candidates, matched rule ids, ambiguities and
warnings.

---

## 2. Preprocessing guarantees

The preprocessor may normalize spelling but may not change meaning:

* Case folding for matching, Unicode NFKC-style typographic folding
  (`—` → `-`, `≥` → `>=`, curly quotes → straight quotes) and whitespace
  collapse.
* Contractions expand into full tokens (`don't` → `do not`, `isn't` →
  `is not`, `cannot` → `can not`) so the negation word survives tokenization.
* No stopword removal, no punctuation stripping and no cue deletion. `not`,
  `no`, `without`, `excluding`, `except`, `neither`, `nor`, `less`, `greater`
  and `than` are preserved verbatim.
* Every normalized character maps back to the raw query.
  `PreprocessedQuery.original_text(start, end)` returns the user's original
  spelling, including the contraction that expanded.
* Token indexes are sequential and stable; preprocessing is deterministic.
* Blank, whitespace-only and non-string input raises `EmptyQueryError`.

Consequence: downstream evidence can quote the original request even though
matching happens on normalized text.

---

## 3. Negation detection and scope

Negation is recorded as a marker with a span and a scope, never as a bare
boolean.

| Scope | Surface examples | Canonical destination |
|---|---|---|
| `operation` | `do not sum`, `never show`, `without summing`, `no need to calculate`, `not to filter` | `ModifierSpec(negated=True, scope=operation)` |
| `predicate` | `is not`, `are not`, `does not`, `have no`, `not greater than`, `not between` | `neq`, inverted comparison, or `between` with leaf negation |
| `value` | `excluding`, `except`, `without`, `other than`, `apart from`, `not in`, `neither ... nor`, `non-active` | `not_in` / negated membership group |

Compound negation is flagged separately for `not (...)`, `never show ... where`,
`no rows with ...` and `neither ... nor`.

**Comparison idioms are not negation.** The following are recorded as
comparison phrases with their canonical operators and are excluded from
negation markers:

`no less than`, `not less than`, `no more than`, `not more than`,
`no greater than`, `not greater than`, `no fewer than`, `not fewer than`,
`at least`, `at most`, `greater than`, `more than`, `higher than`,
`less than`, `fewer than`, `lower than`, `over`, `under`, `above`, `below`.

`not only` and `no. of` are also excluded. This prevents double inversion:
`salary not less than 50000` is `gte 50000`, not the negation of `lt`.

---

## 4. Condition canonicalisation

Surface forms are normalized into exactly four canonical shapes.

| Surface query | Canonical result |
|---|---|
| `department is not IT` | `neq "IT"` |
| `department isn't IT` | `neq "IT"` |
| `department != IT` | `neq "IT"` |
| `department is not equal to IT` | `neq "IT"` |
| `department not in IT, HR, Finance` | `not_in ("IT", "HR", "Finance")` |
| `department not in (IT, HR)` | `not_in ("IT", "HR")` |
| `department in IT or HR` | `in ("IT", "HR")` |
| `salary not between 10000 and 20000` | `between 10000..20000`, `negated=True`, `scope=predicate` |
| `not (department is IT and salary > 50000)` | `ConditionGroup(AND, negated=True, scope=predicate)` |
| `neither department is IT nor salary > 50000` | `ConditionGroup(OR, negated=True, scope=predicate)` |
| `salary no less than 50000` | `gte 50000` |
| `salary at most 50000` | `lte 50000` |
| `salary 50k or more` | `gte 50000` |
| `salary 50k+` | `gte 50000` |
| `salary 50k or less` | `lte 50000` |

Grammar properties:

* A condition requires an explicit field and a recognized operator.
* Plain conjunctions stay flat (`conditions`); OR and nested parentheses
  produce a `condition_group`. Flat and grouped forms are never both populated.
* Scalar and membership negation never set the leaf `negated` flag. The flag is
  valid only for `between` with `scope=predicate`, as fixed at Checkpoint A.
* A trailing exclusion appends `not_in` when exactly one field is in scope.
* With several candidate fields, no exclusion condition is invented: the values
  stay as evidence and `ambiguous-exclusion-field` is emitted.
* Sheet references (`in the Employees sheet`, `in the sheet 'Q1 Data'`) are
  removed from membership interpretation and become sheet entities.
* A quoted value keeps its inner text (`"Research and Development"`).
* A bare number (`salary 50000`) is not guessed as equality.
* An aggregate reference (`more than the average salary`) is not a literal.
* Field and value spans refer to the original query text.

---

## 5. Unresolved-filter evidence

Phase 1 has no null operator and does not resolve columns until the workbook is
known. These patterns therefore preserve evidence and warn rather than invent a
condition:

| Pattern | Query example | Evidence | Warning prefix |
|---|---|---|---|
| Value-only exclusion | `employees who are not in Sales` | `Sales` value | `unresolved-filter-field` |
| Threshold without a field | `employees making 50k or more` | `50000` number | `unresolved-filter-field` |
| Bare comparison value | `employees not earning more than 50000` | `50000` number | `unresolved-filter-field` |
| Missing value | `staff without a manager`, `with no manager` | `manager` column | `missing-value-filter` |
| `neither ... nor` without a field | `neither IT nor HR` | both values | `unresolved-filter-field` |
| Ambiguous trailing exclusion | `department is IT and salary > 50000 excluding HR` | `HR` value | `ambiguous-exclusion-field` |
| Negated phrase without a column | `don't show rows where department is IT` (no parse) | — | `negation-without-predicate` |
| Negated whole expression | `don't show rows where department is IT` | inverted `neq` | `negated-filter-expression` |
| Aggregate comparison | `earning more than the average salary` | `ComparisonSpec` | `aggregate-comparison` |
| Operation negation | `do not sum salary` | modifier | `operation-negated` |
| Unsupported aggregate | `median salary` | `UNKNOWN` intent | `unsupported-aggregate` |
| No intent rule | `xyzzy` | `UNKNOWN` candidate | `intent-not-recognized` |
| Multiple aggregates | `sum and average salary` | first function + warning | `multiple-aggregate-functions` |
| Near-tied incompatible intents | chart vs. pivot phrasing | candidates retained | `intent-ambiguity` |

Warnings are deterministic, de-duplicated and preserved through
`NLUResult.warnings`. They are plain structured strings in Step 3; conversion
into clarification payloads belongs to Step 5.

---

## 6. Intent engine

The engine is rules-first and dominance-based:

1. `FormulaWrite` (`write ... formula`) outranks everything.
2. Future-phase intents (`Lookup`, `CreateChart`, `PivotSummary`) outrank
   schema and Phase 1 candidates.
3. `SchemaQuery` outranks Phase 1 candidates and suppresses their condition
   evidence (listing columns is not a filter).
4. The highest-confidence Phase 1 candidate wins among `Aggregate`,
   `FilterRows` and `SortRows`.

Aggregate, filter and sort evidence compose in one result. For example
`show employees where department is IT and salary > 50000 sorted by salary
descending` yields two conditions and one sort, while `sum salary sorted
descending` is an `Aggregate` with a direction-only sort.

Intent rules are declared in `INTENT_RULES` with unique ids, an explicit
confidence, an optional aggregate function and a human reason. Matched ids are
returned in `RuleInterpretation.matched_rule_ids` for auditability.

**Unsupported aggregates.** `median`, `mode`, `stddev` and other non-approved
functions are detected and return `Intent.UNKNOWN` with an
`unsupported-aggregate` warning. They are never mapped onto `AVERAGE`, `MIN` or
any other approved function.

**Future intents.** Lookup, chart and pivot requests are recognized now and
will be rejected at planning by `UnsupportedOperationError`. They are never
silently downgraded to a Phase 1 intent.

**Operation negation.** `do not sum salary` still produces aggregate evidence,
but sets `ModifierSpec(negated=True, negation_scope=operation)` and warns once.
No later stage may execute it without explicit confirmation.

**Minimum/maximum.** `minimum salary` / `maximum salary` are aggregate MIN/MAX,
not requests to select a single row. Row superlatives require a row noun
(`employees with the highest salary`) and become `SortRows(limit=1)`.

---

## 7. Evidence: dedicated tests

The five Step 3 test files contain **147 collected test cases** (93 test
functions, parametrized).

| Area | Representative test |
|---|---|
| Negation cues are never removed | `test_negation_and_comparison_cues_are_never_removed` |
| Contraction expansion keeps `not` | `test_contraction_expansion_keeps_the_negation_word` |
| Typographic normalization | `test_typographic_characters_are_normalized` |
| Raw-span fidelity | `test_span_mapping_points_back_to_the_raw_query`, `test_unicode_symbol_span_maps_to_the_original_symbol` |
| Scope classification | `test_scalar_predicate_negation_scope`, `test_membership_negation_scope`, `test_operation_negation_scope` |
| Comparison idioms are not negation | `test_comparison_idioms_are_not_treated_as_negation` |
| `not only` / `no. of` exclusions | `test_not_only_is_not_negation`, `test_no_of_phrase_is_not_negation` |
| Compound negation | `test_neither_nor_is_compound_negation`, `test_negated_expression_is_detected` |
| Canonical `neq` | `test_scalar_negation_canonicalises_to_neq`, `test_contraction_negation_canonicalises_to_neq` |
| Canonical `not_in` | `test_membership_negation_canonicalises_to_not_in`, `test_parenthesised_membership_list_is_supported` |
| Negated `between` | `test_negated_between_uses_leaf_negation` |
| Negated groups | `test_negated_compound_becomes_a_negated_group`, `test_neither_nor_group_is_negated_or` |
| Nested AND/OR | `test_nested_or_inside_and_is_preserved` |
| Exclusion handling | `test_exclusion_with_one_field_appends_not_in`, `test_exclusion_with_multiple_fields_is_ambiguous` |
| Sheet phrases are not filters | `test_sheet_reference_is_not_a_membership_filter` |
| Postfix thresholds | `test_postfix_thresholds_are_parsed` |
| No guessed equality | `test_bare_number_is_not_guessed_as_equality` |
| Aggregate reference is not a literal | `test_aggregate_reference_is_not_a_literal` |
| Missing-value evidence | `test_missing_value_predicate_is_preserved_as_evidence` |
| Threshold without a field | `test_threshold_without_a_field_is_reported` |
| Expression negation inversion | `test_expression_negation_inverts_the_leaf_operator` |
| Intent selection and evidence | `test_filter_intent_and_rule_evidence` |
| Aggregate intents | `test_aggregate_intents` |
| Minimum/maximum are not row selection | `test_minimum_and_maximum_are_not_row_selections` |
| Sort, top-N and superlatives | `test_sort_intent_and_spec`, `test_top_limit_is_attached_to_the_sort`, `test_superlative_row_selection` |
| Formula-write dominance | `test_formula_write_beats_aggregate` |
| Schema condition suppression | `test_schema_query_suppresses_condition_evidence` |
| Future intents recognized | `test_future_phase_intents_are_recognised` |
| Unsupported aggregate | `test_unsupported_aggregate_is_unknown_and_not_substituted` |
| Operation negation | `test_operation_negation_sets_the_modifier_and_warns_once` |
| Aggregate comparison | `test_aggregate_comparison_selects_filter_rows` |
| Sheet entity | `test_sheet_entity_is_extracted`, `test_quoted_sheet_name_entity_is_extracted` |
| End-to-end negation categories | `test_all_negation_categories_survive_end_to_end` |
| End-to-end canonical forms | `test_scalar_negation_is_neq_end_to_end`, `test_membership_negation_is_not_in_end_to_end`, `test_negated_between_is_preserved_end_to_end`, `test_negated_compound_is_preserved_end_to_end` |
| Filter and sort compose | `test_filter_and_sort_compose_in_one_query` |
| Result contract round-trip | `test_result_round_trips_through_json` |
| Determinism | `test_rule_layer_is_deterministic` |

Test-location summary:

| File | Test cases |
|---|---|
| `tests/unit/test_nlu_preprocessing.py` | 30 |
| `tests/unit/test_nlu_negation.py` | 23 |
| `tests/unit/test_nlu_conditions.py` | 40 |
| `tests/unit/test_nlu_rules.py` | 32 |
| `tests/integration/test_nlu_pipeline.py` | 22 |
| **Total** | **147** |

Full suite: **319 passed** (`cd backend; ..\.venv\Scripts\python.exe -m pytest`),
comprising the unchanged 146 Step 0–2 tests, 147 rule-engine cases and 26
final-verification cases.

---

## 8. Acceptance criteria

| # | Criterion | Status | Evidence |
|---|---|---|---|
| C1 | Preprocessing never removes `not/no/without/excluding/except/neither/less than/greater than` | **Pass** | `test_negation_and_comparison_cues_are_never_removed`, `test_stopwords_are_preserved` |
| C2 | Contractions expand without losing negation, and spans map to raw text | **Pass** | `test_contraction_expansion_keeps_the_negation_word`, `test_span_mapping_points_back_to_the_raw_query` |
| C3 | Negation is classified by operation, predicate and value scope | **Pass** | `test_scalar_predicate_negation_scope`, `test_membership_negation_scope`, `test_operation_negation_scope` |
| C4 | Comparison idioms are not treated as negation (no double inversion) | **Pass** | `test_comparison_idioms_are_not_treated_as_negation` |
| C5 | Scalar → `neq`, membership → `not_in`, bounded → negated `between`, compound → negated group | **Pass** | canonical-form tests in §7 |
| C6 | Leaf negation is used only for `between`; flat and grouped conditions are exclusive | **Pass** | `test_scalar_and_membership_negation_never_use_the_leaf_negated_flag`, `test_negated_compound_becomes_a_negated_group` |
| C7 | Nested AND/OR, parenthesized lists and `neither ... nor` are preserved | **Pass** | `test_nested_or_inside_and_is_preserved`, `test_parenthesised_membership_list_is_supported`, `test_neither_nor_group_is_negated_or` |
| C8 | Exclusions append `not_in` only with one unambiguous field; ambiguity warns | **Pass** | `test_exclusion_with_one_field_appends_not_in`, `test_exclusion_with_multiple_fields_is_ambiguous` |
| C9 | Missing or incomplete filters become evidence plus warnings, never invented columns | **Pass** | `test_missing_value_predicate_is_preserved_as_evidence`, `test_threshold_without_a_field_is_reported`, `test_ambiguous_exclusion_requests_clarification` |
| C10 | Unsafe tokenizations are avoided: bare numbers, sheet phrases and aggregate references are not misread | **Pass** | `test_bare_number_is_not_guessed_as_equality`, `test_sheet_reference_is_not_a_membership_filter`, `test_aggregate_reference_is_not_a_literal` |
| C11 | Aggregate, filter and sort intents compose; formula write and schema dominance hold | **Pass** | `test_filter_and_sort_compose_in_one_query`, `test_formula_write_beats_aggregate`, `test_schema_query_suppresses_condition_evidence` |
| C12 | Unsupported aggregates are never substituted; future intents are recognized unfiltered | **Pass** | `test_unsupported_aggregate_is_unknown_and_not_substituted`, `test_future_phase_intents_are_recognised` |
| C13 | Operation negation is recorded as a modifier with a warning and is never executable | **Pass** | `test_operation_negation_is_never_executable_evidence` |
| C14 | The rule layer is deterministic and round-trips through JSON | **Pass** | `test_rule_layer_is_deterministic`, `test_result_round_trips_through_json` |
| C15 | Full test suite passes | **Pass** | **319 passed** |

---

## 9. Known limitations declared at this checkpoint

These are explicit scope boundaries, not silent failures:

* Rules are lexical and English-only. Recall is intentionally narrower than a
  semantic model's; precision is the priority.
* There is no ML classifier, no TF-IDF/embeddings fallback and no model-derived
  score in this layer. Those arrive in Step 4.
* There is no confidence gate and no clarification object. Ambiguity is
  represented as candidates, a top-two gap and warning strings; Step 5 turns
  them into decisions.
* Missing-value filters (`with no manager`) are evidence only. Phase 1 has no
  null operator, so the planner and resolver must define the convention before
  this can execute.
* Entity evidence carries raw and normalized text only; it is not yet resolved
  against a `WorkbookSchema`. Workbook-aware resolution is a later step.
* A schema query suppresses condition parsing by design; a request that both
  asks for schema and filters is handled as schema first.
* Lookup, chart and pivot requests are recognized but blocked at planning time
  by phase gating.
* Multi-intent composition is limited to Phase 1 aggregate/filter/sort.
  Future-phase intents are mutually exclusive with each other.
* Numeric suffixes are limited to the declared `k/m/b` family; a bare number is
  never inferred as equality.
* Typographic normalization covers common punctuation and comparison symbols,
  not arbitrary Unicode confusables.

---

## 10. Final pre-Step-4 verification

Four additional checks were executed before starting Step 4. Every check is an
executable test, not a code inspection claim. All **26 new cases pass**, and the
full suite remains green at **319 passed in 8.60s**.

### 10.1 Negated AND/OR groups have the intended logical meaning

`tests/integration/test_nlu_group_semantics.py` evaluates the canonicalised
condition tree against concrete rows, using a small reference evaluator that
implements `eq/neq/gt/gte/lt/lte/between/in/not_in`, leaf negation and group
negation. The four rows are:

| Row | Department | Salary |
|---|---|---|
| r0 | IT | 60,000 |
| r1 | IT | 40,000 |
| r2 | HR | 60,000 |
| r3 | HR | 40,000 |

| Query | Evaluated result |
|---|---|
| `not (department is IT and salary > 50000)` | r1, r2, r3 |
| `not (department is IT or salary > 50000)` | r3 |
| `neither department is IT nor salary > 50000` | r3 — identical truth table to the negated OR |
| `department is not IT and salary > 50000` | r2 — proves group negation is **not** leaf negation |
| `department is IT and (salary > 100000 or salary < 50000)` | r1 — nested group honoured |
| `salary between 10000 and 50000` | r1, r3 |
| `salary not between 10000 and 50000` | r0, r2 — exact complement |

The file also verifies both De Morgan pairs over every row:

* `not (A and B)` ≡ `not A or not B`
* `not (A or B)` ≡ `not A and not B`

and that a negated group is the exact complement of the corresponding positive
group. Result: **10/10 passed**.

### 10.2 Operation-negation evidence cannot trigger execution

`tests/integration/test_nlu_safety_boundaries.py` confirms:

* `do not sum salary` still yields aggregate `SUM` evidence, but sets
  `ModifierSpec(negated=True, negation_scope=operation)` and exactly one
  `operation-negated` warning stating it must not be executed without explicit
  confirmation.
* `never show salary below 50000` keeps the modifier and warning through a JSON
  round-trip, so the evidence cannot be lost in serialization.
* `OperationPlan.model_fields` is exactly `schema_version`, `plan_id`, `query`,
  `nodes`. No plan model (scan, filter, aggregate, sort, emit, write, lookup,
  join, chart, pivot) has `modifiers` or `negation_scope`, and `NodeKind` has no
  negation node. Operation negation therefore has no executable representation.
* The `execution` package exposes no NLU objects or NLU-annotated entry point,
  and the existing architecture guard asserts that `execution/` never imports
  `excel_assistant.nlu`.
* No planner or executor is implemented in Step 3; the validated
  `OperationPlan` is the only executable artefact.

Conclusion: operation negation exists only as non-executable NLU evidence. It
cannot reach execution without a future planner explicitly translating a
confirmed intent, and the Phase 1 AST cannot represent it even then.

### 10.3 Future-phase intents remain blocked by phase gating

The same safety file builds real `OperationPlan` objects and calls
`validate_phase`:

| Node | Required phase | Blocked at | Allowed at |
|---|---|---|---|
| `lookup` | 2 | phase 1 | phase 2 |
| `chart` | 3 | phases 1–2 | phase 3 |
| `pivot` | 4 | phases 1–3 | phase 4 |

Every blocked case raises `UnsupportedOperationError` with
`operation`, `required_phase` and `current_phase` in `details`. The NLU
recognises `LOOKUP`, `CREATE_CHART` and `PIVOT_SUMMARY`, and `intent_phase()`
returns 2, 3 and 4 respectively. Recognition never bypasses gating.

### 10.4 Deterministic NLU and offline operation

`tests/architecture/test_nlu_offline_determinism.py` runs subprocesses so that
other tests cannot mask a dependency:

* An 11-query corpus covering filters, negated groups, `neither/nor`,
  `not_in`, sorting, aggregation, schema, missing values, unsupported
  aggregates, chart and pivot is serialized with
  `model_dump(mode="json")`. Output is byte-identical under
  `PYTHONHASHSEED=0`, `1` and `424242`.
* Five repeated in-process serializations produce identical bytes.
* With `socket.socket`, `socket.create_connection` and `socket.getaddrinfo`
  patched to raise, all 11 queries still run. No `spacy`,
  `sentence_transformers`, `torch`, `sklearn` or `pandas` module is imported.
* After import, `HF_HUB_OFFLINE`, `TRANSFORMERS_OFFLINE` and
  `HF_HUB_DISABLE_TELEMETRY` are all `1`.

### 10.5 Verification summary

| # | Check | Test file | Cases | Result |
|---|---|---|---|---|
| 1 | Negated AND/OR evaluation semantics | `tests/integration/test_nlu_group_semantics.py` | 10 | **Pass** |
| 2 | Operation negation cannot trigger execution | `tests/integration/test_nlu_safety_boundaries.py` | 4 | **Pass** |
| 3 | Future intents blocked by phase gating | `tests/integration/test_nlu_safety_boundaries.py` | 9 | **Pass** |
| 4 | Deterministic and offline NLU | `tests/architecture/test_nlu_offline_determinism.py` | 3 | **Pass** |
| | **Total new verification cases** | | **26** | **Pass** |

Full suite after verification: **319 passed**.

---

## 11. Next step

Step 4: semantic model evaluation — TF-IDF + logistic regression and optional
sentence-transformer candidates, trained and evaluated offline with recorded
artefacts, followed by **Checkpoint D**. Checkpoint C is approved for Step 4
entry.
