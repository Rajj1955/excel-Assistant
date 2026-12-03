# Architecture

## Pipeline

```
User Input
  → NLP Preprocessing            (spaCy; negation-preserving token handling)
  → Intent Classification        (rules first; TF-IDF+LR; MiniLM+LR fallback)
  → Entity Extraction            (regex, EntityRuler, semantic headers)
  → Workbook-Aware Resolution    (exact → normalized → alias → fuzzy → semantic)
  → Confidence Orchestration     (rules-first; calibrated advisory fallback; 0.80 rule gate)
  → Operation Planning           (read-only, evidence-only, phase-gated)
  → Independent Validation       (no mutation or repair)
  → Validated AST                (single execution hand-off)
  → Formula Generation           (formula string + explanation)
  → Independent Evaluation       (pandas, same AST)
  → Excel Execution              (safe copy/backup, atomic save)
  → Result Validation            (lint + tolerance comparison)
  → Final Output                 (AssistantResponse)
```

## Layer responsibilities

| Package | Responsibility | Must not |
|---|---|---|
| `schemas/` | Versioned Pydantic v2 contracts | contain logic |
| `runtime/` | Capability probes, lazy model registry | import ML libs at package import |
| `normalization.py` | Shared text normalization and canonical header keys | perform entity resolution |
| `workbook/` | Safe loading, header resolution, schema extraction | interpret natural language or write files |
| `nlu/` | Preprocess, negation analysis, conditions, entities, rules-first intents | touch workbooks, classify with ML, gate confidence (Steps 4–5) |
| `confidence/` | Calibration, local advisory fallback, rules-first decision mapping | override rules evidence, invent parameters, execute workbooks |
| `planning/` | Decision + schema → candidate AST; staged resolution; independent validation | reinterpret the query, repair an invalid plan, modify workbooks, generate formula strings or execute |
| `formula/` | Function metadata, AST → formula string, lint | execute anything or write files |
| `execution/` | Independent evaluation, preflight, safe writing, validation | import `nlu`, accept a raw plan or be a pipeline facade |
| `pipeline.py` | One end-to-end library facade and the CLI `run` surface | re-interpret the query, bypass the validated hand-off or add a web framework |
| `dialogue/` | Clarification contracts; resume flows are deferred | invent resolutions |
| `training/` | Offline training and evaluation | run at request time |

## Invariants

1. **The planner never writes.** Only `execution/` touches files.
2. **The executor never re-reads the user query.** The only admission token is
   a `ValidatedPlan` accepted through `require_validated_plan()`; raw
   `OperationPlan` objects, dicts and look-alikes are rejected. `execution/`
   cannot import `nlu/` (architecture test).
3. **No guessing.** Any multi-candidate resolution yields a clarification.
4. **Range beats column.** Explicit ranges are applied at `Scan` before any
   column reference.
5. **Phase gating.** Phase 1–4 node types are implemented and declared; only
   the configured phase executes. Chart nodes require phase 3 and pivot nodes
   require phase 4. Unsupported nodes raise a structured
   `UnsupportedOperationError`.
6. **Provenance.** Written formulas, independently computed values and Excel
   recalculation state are separate fields that are never conflated.
7. **Negation is never discarded.** Preprocessing preserves every cue; scalar
   negation is canonicalised to `neq`, membership negation to `not_in`, a
   negated bounded predicate keeps leaf negation, and a negated compound becomes
   a negated `ConditionGroup`. Missing information is reported, never guessed.
 8. **Rules outrank semantic advice.** A resolved deterministic rule is the
    authority; an advisory model prediction can never replace it, fill a missing
    parameter or unlock a future phase.
 9. **A calibrated score is not an execution token.** High confidence on a
    familiar template still requires confirmation before any downstream action.
 10. **The planner does not reinterpret.** It translates existing `ConditionSpec`,
     `ConditionGroup`, `SortSpec`, entity and resolution evidence only. A missing
     field, value, target or operator is rejected, never guessed.
 11. **Validation never repairs.** `validate_plan()` returns a `ValidatedPlan`
     wrapping the same immutable AST on success, or a typed rejection; it does
     not substitute fields, operators, values or nodes.
 12. **Only a validated AST crosses the execution boundary.** Deserialization
     passes through the same gate, raw plans are rejected at admission, rejected
     outcomes carry `plan=None`, and future-phase node kinds stay blocked even
     if the phase configuration is raised.
  13. **Only the safe writer mutates a workbook.** Formula generation,
      evaluation and preflight are read-only. Copy writes never touch the source;
      in-place policies require an explicit caller choice and use backup plus
      atomic replacement.
  14. **Provenance is reported, never inferred.** Written formulas,
      `pandas-independent` values, `fullCalcOnLoad` and `recalc_state=pending`
      are separate facts. Preflight fidelity risks and uncached source formula
      cells are warnings, never silently coerced values.
  15. **The facade is thin and offline.** `pipeline.run_query()` interprets the
      query exactly once, returns the shared API envelope for every outcome and
      forwards only the validated token to Step 7. The CLI is a JSON adapter;
      there is no HTTP execute surface.

## Offline policy

* Offline environment defaults are installed when `excel_assistant` is
  imported.
* spaCy and sentence-transformers are loaded lazily, once per process, behind
  a lock.
* sentence-transformers loading requires the model to exist in the local HF
  cache; a missing model raises `ModelUnavailableError` and callers fall back
  to rules + TF-IDF.
* No code path downloads models during a query.

## Confidence model

`ConfidenceReport` tracks five independent dimensions:

| Dimension | Meaning | Gate |
|---|---|---|
| `intent` | Classifier/rule confidence | ≥ configurable 0.80 |
| `entity_resolution` | Resolver score for required columns | ≥ configurable 0.85 |
| `schema_validity` | Workbook schema reliability and type compatibility | boolean requirement |
| `required_parameters` | Fraction of required parameters present | must be 1.0 |
| `ambiguity` | 0 = unambiguous, 1 = fully ambiguous | top-two gap ≥ 0.10 |

## Workbook intelligence (Step 2)

```
Path
  → extension + container validation (OLE2 password detection, ZIP parts)
  → streamed SHA-256 identity
  → two read-only openpyxl views (formulas, cached values)
  → per-sheet header grid (merged-range fill-forward)
  → data rectangle scan (types, samples, blanks, formula/error flags)
  → SheetMeta / WorkbookSchema + structured warnings + reliability
```

* `workbook/source.py` is the only place that opens a user workbook for
  schema extraction. It never saves, and it closes both handles in a `finally`
  block.
* `workbook/headers.py` preserves Excel's merge geometry. A merged value lives
  at the anchor; fill-forward is explicit and auditable through `is_merged` and
  `fill_forward_applied`. Empty headers are never guessed.
* `workbook/extraction.py` scans the configured table region. It records
  `row_count` (including interior blank rows), addressable columns (skipping
  blank separators), inferred types, samples and diagnostics.
* Unknown values stay unknown: uncached formula results and Excel error values
  are never coerced to `0` or text.
* Reliability is conservative: only ERROR-severity structural failures make a
  worksheet — and therefore the workbook — unreliable. Duplicate/empty headers,
  mixed types and blank rows/columns are warnings consumed later by entity
  resolution and clarification.
* Header text and its normalized forms come from `excel_assistant.normalization`
  so contracts, extraction and resolution cannot drift. Structural identity is
  still `<sheet>!<letter>`; `header_key` is a matching aid only.
* The CLI exposes `python -m excel_assistant.cli schema <workbook>` for
  inspection; it prints the same `WorkbookSchema` JSON used by the backend.

See [`CHECKPOINT_B.md`](CHECKPOINT_B.md) for the warning taxonomy and evidence.

## Natural-language understanding (Step 3)

```
Raw query
  → normalization + tokenization      (case, typographic folding, contractions, raw-span map)
  → negation analysis                 (operation / predicate / value scopes)
  → condition parsing                 (field + operator grammar, canonical negation)
  → entity extraction                 (columns, values, sheets, sorts, superlatives)
  → rules-first intent classification (dominance + composability)
  → NLUResult                         (conditions or condition_group, evidence, warnings)
```

* Preprocessing never deletes tokens. Stopwords, punctuation and every negation
  or comparison cue survive; each normalized character maps back to the raw
  query so evidence can quote the user's own wording.
* Comparison idioms (`no less than`, `not more than`, `at least`, `at most`) are
  recorded as comparison phrases, not negation cues, which prevents double
  inversion.
* Canonical negation forms are fixed by contract: `neq` (scalar), `not_in`
  (membership), `between` with leaf `negated=True` and `scope=predicate`
  (bounded range), and a `ConditionGroup` with `negated=True` (compound).
  Scalar and membership negation never set the leaf negated flag.
* A condition requires an explicit field and operator. Value-only patterns keep
  their value evidence and emit `unresolved-filter-field`; missing-value phrases
  emit `missing-value-filter` because Phase 1 has no null operator. Neither
  invents a column.
* Intent selection is dominance-based: formula write beats future-phase intents,
  future-phase intents beat schema queries, and schema queries beat Phase 1
  candidates. Aggregate, filter and sort evidence compose in one result.
* Unsupported aggregates return `Intent.UNKNOWN` with a structured warning.
  Future-phase intents are recognised and later rejected by
  `UnsupportedOperationError`; they are never substituted.
* The layer is tagged `NLULayer.RULES` and is deterministic. Semantic models
  are trained and evaluated separately in Step 4; confidence gating (Step 5)
  is not part of this layer.

See [`CHECKPOINT_C.md`](CHECKPOINT_C.md) for the rule catalogue and evidence.

## Semantic model evaluation (Step 4)

```
JSONL dataset (450 labelled phrases)
  → shared NLU normalization       (identical to rules and future inference)
  → deterministic stratified split seed=42
  → TF-IDF word+char features  OR  local sentence-transformer embeddings
  → balanced logistic regression
  → held-out + 5-fold CV metrics + disjoint handcrafted probe slice
  → versioned joblib artefact + JSON evaluation report
```

* Training is explicit and offline. Importing `excel_assistant.training` does
  not import scikit-learn, joblib, pandas, spaCy or torch and makes no network
  calls. A missing local sentence-transformer model raises
  `ModelUnavailableError`; it is never downloaded at startup or at query time.
* Both classifiers consume `preprocess_query(...).normalized`, so training and
  inference cannot drift. Word n-grams preserve comparison tokens such as
  `<=`; `char_wb` features improve paraphrase robustness.
* The transformer is not persisted. The embedding artefact stores only the
  linear classifier, metadata and the expected feature configuration; the
  local embedder is supplied at load time.
* Every artefact and report records `dataset_hash`, `config_hash`, `seed`,
  `artifact_version` and library versions. Evaluation refuses to score an
  artefact against a different dataset or configuration.
* The probe set (72 handcrafted queries, eight per intent) is never used for
  fitting. Its accuracy is reported next to the template held-out score so the
  overfitting gap is visible.
* Step 4 does not alter `interpret_query`, add a final confidence gate or
  select a model at runtime. The NLU layer remains `NLULayer.RULES`.

See [`CHECKPOINT_D.md`](CHECKPOINT_D.md) for measured results.

## Confidence orchestration (Step 5)

```
interpret_query(query)                (unchanged, NLULayer.RULES)
  -> rules vetoes                     (phase gate, unsupported/negated/opaque filters)
  -> rules resolved at >= 0.80?       yes -> PROCEED, model never loaded
  -> no                               -> advisory calibrated fallback
       -> phase gate / UNKNOWN / conflict -> REJECT or CONFLICT clarification
       -> calibrated band             high / medium / low
       -> band + parameter check      clarification; no semantic-only PROCEED
  -> ConfidenceDecision               (original NLUResult carried through unchanged)
  -> to_assistant_response            (stable ok / clarification / unsupported / error)
```

* `schemas/confidence.py` adds `ModelPrediction`, `CalibrationProfile`,
  `CalibrationBundle`, `ConfidenceDecision`, `ConfidenceBand`,
  `ConfidenceSource` and `CalibrationMethod` without changing any Step 1–4
  contract (enforced by an architecture test).
* `confidence/calibration.py` fits one temperature on the stratified held-out
  split by grid-search NLL using only the standard library. It records raw and
  calibrated reliability diagrams on both held-out and disjoint probe slices;
  raw LR probabilities are never used as confidence at query time.
* `confidence/artifacts.py` persists a versioned bundle with model, dataset,
  config and model-byte hashes, and verifies both config drift and calibrated
  model drift on load. Missing/invalid/drifted bundles raise typed errors; the
  orchestrator turns these into a rules-only clarification.
* `confidence/loader.py` loads the local model lazily, only when the rules layer
  did not resolve the query, and never downloads. The transformer is never
  pickled (Step 4 behaviour is reused unchanged).
* `confidence/orchestrator.py` owns the fixed decision order. Step 3 warnings,
  negation and unresolved-filter evidence are copied into the decision's
  `confidence.notes` and wire response, and Step 3 ambiguity/unresolved filters
  downgrade a high model score to clarification.
* `confidence/responses.py` maps the decision to the existing
  `AssistantResponse` envelope: `PROCEED` → `ok`, `CLARIFY` →
  `clarification_required`, phase/unsupported → `unsupported`, low-confidence
  rejection → `error` with `code=low_confidence`.

See [`CHECKPOINT_E.md`](CHECKPOINT_E.md) for thresholds, calibration evidence
and decision-flow examples.

## Operation planning (Step 6)

```
ConfidenceDecision (rules PROCEED only) + WorkbookSchema + AppConfig
  -> OperationPlanner
       -> verify decision/source/blockers/phase
       -> resolve existing entity evidence (prior/exact/normalized/alias/fuzzy)
       -> translate ConditionSpec/ConditionGroup into AST predicates
       -> assemble Scan/Filter/Aggregate/Sort/Emit/Write nodes
  -> validate_plan()
       -> contracts, node order, reachability, role-scoped sheet access, bounded A1
       -> ranges, field identity, literal types, operators, schema version,
          BETWEEN ordering and calendar-date validity
       -> phase gate, terminal nodes, write shape, unreliable-schema gate
  -> ValidatedPlan (sole token; same immutable AST + binding fingerprints)
  -> PlanningOutcome
       -> PLANNED: ValidatedPlan + request-local traces
       -> REJECTED: no plan + typed reason + warnings + details + traces
```

* `schemas/plan.py` derives `plan_id` and `content_hash()` from canonical AST
  content only; query, workbook and phase metadata are provenance.
* `schemas/planning.py` separates the executable AST from non-executable
  evidence and issues an opaque `ValidatedPlan` token. `OperationPlan` never
  contains resolution traces, warnings or raw evidence.
* `planning/resolution.py` never uses semantic candidates and never chooses the
  first tied column; ties produce `ambiguous-field` with candidate details.
* `planning/translation.py` copies operators, values and bounds. Negated
  bounded predicates are carried by a `FilterGroup.negated=True`, not rewritten
  to `not_in`; nested logical groups retain their shape.
* `planning/types.py` and `planning/validation.py` reject incompatible literals
  and operators instead of coercing them. The validator also rejects unreachable
  nodes, unbound cross-sheet fields, cross-sheet fields in ordinary filter/sort/
  aggregate nodes, out-of-grid A1 targets, malformed ranges, unknown schema
  versions, inverted `BETWEEN` bounds, invalid calendar dates and aggregate
  references on non-numeric fields; it is the sole token issuer.
* Exact Phase 2 lookups resolve the scan/context sheet and the lookup source
  sheet independently. Both lookup and return fields must resolve to the same
  lookup source worksheet; split key/return sheets remain rejected.
* Exact Phase 2 joins use the canonical `Scan -> Join -> Emit(TABLE)` shape. The
  leading scan sheet is the left side; `JoinNode.right_sheet` binds the second
  worksheet. Planning requires explicit projections with unique aliases and
  comparable key column types. Validation admits only `INNER`/`LEFT`, rejects
  duplicate aliases, cross-side field/side mismatches, lookup/filter/sort/
  aggregate/write nodes and any non-table emit. The evaluator loads the right
  sheet as a cached-value frame, reuses exact lookup key rules (no coercion,
  wildcards or approximate matching, exact decimal numeric identity), rejects
  duplicate right keys with a typed error, allows duplicate left keys and
  preserves left-row order. Rules evidence withholds approximate/fuzzy join
  wording, repeated join or projection clauses and aliases containing projection
  cues instead of reducing them to a partial join. Join plans are evaluator-only:
  formula generation returns `None` for their table shape.
* `planning/a1.py` provides one bounded A1 cell/range parser for scan ranges and
  write targets.
* `planning/serialization.py` uses canonical JSON, reports malformed payloads as
  typed `PlanningError`s and deserializes through the same validation gate, so it
  cannot return an unvalidated AST.
* `planning/planner.py` is a pure transformation with request-local traces that
  are preserved on both build-time and validation-time rejections. Architecture
  tests forbid execution/formula/workbook-writer imports, hidden file writes,
  formula-string literals and a private AST vocabulary inside `planning/`.
* Phase 3 charts (3A and 3B) use the canonical `Scan -> Chart` shape. `ChartNode`
  is admitted only when the configured phase is 3 or later. Validation requires
  exactly one terminal chart node, a supported type
  (`BAR`/`COLUMN`/`LINE`/`PIE`/`DOUGHNUT`/`AREA`), one category field, distinct
  numeric value fields, and all fields bound to the scan worksheet. `PIE` and
  `DOUGHNUT` require one value field; `AREA` accepts multiple. `SCATTER` and
  bubble requests are withheld before planning and are never substituted.
* Phase 4 static pivots use the canonical `Scan -> Pivot` terminal shape.
  `PivotNode` is admitted only at phase 4. Validation requires exactly one
  pivot node and one scan node, at least one row field and one value field, all
  fields bound to the scan sheet, unique structural roles and value aliases, no
  aggregate-referencing filters, only `SUM`/`COUNT`/`AVERAGE`/`MIN`/`MAX`, and
  numeric value fields for every aggregate except `COUNT`. `RECIPE_ONLY` output
  is rejected; only `SUMMARY_TABLE` is executable. The evaluator groups cached
  values in first-seen order, keeps blanks, errors and missing values distinct,
  applies validated filters and totals, enforces `phase.pivot_cell_cap` (default
  50,000 summary cells), and rejects a grand-total cross-check mismatch. Pivot
  plans bypass formula generation and recalculation validation.
* Formula generation, independent evaluation and safe writing are implemented in
  Step 7. Every public execution entry point calls `require_validated_plan()` or
  `validated_plan_from_outcome()`; raw `OperationPlan` objects, dictionaries and
  look-alikes are rejected at the execution boundary.

See [`CHECKPOINT_F.md`](CHECKPOINT_F.md) for the Step 6 implementation map, AST
examples and test evidence,
[`STEP6_READINESS_RE_AUDIT.md`](STEP6_READINESS_RE_AUDIT.md) for the completed
remediation and execution-readiness verdict, and
[`CHECKPOINT_G.md`](CHECKPOINT_G.md) for the Step 7 implementation map.

## End-to-end facade (Steps 8 and 8.1)

```
run_query(query, workbook) (one call)
  -> ConfidenceOrchestrator  (one interpretation pass, rules first)
  -> plan_operation          (frozen planner, ValidatedPlan only)
  -> execute_validated_plan_detailed
  -> AssistantResponse       (ok / clarification / unsupported / error)
```

`pipeline.py` is the only application facade. It adds no second parser, no raw
plan entry point and no HTTP, API or UI surface. Step 8.1 tightened its response
contract so callers receive the operation result rather than only a success
status:

* `data["execution"]["table"]` contains real `columns`, `rows` and `row_count`
  for filter and sort plans, and the same rows are written to the configured
  workbook table sheet. Scalar formulas remain separate from independently
  computed values and recalculation state.
* `data["columns"]` and `data["workbook_schema"]` carry actual workbook column
  metadata for schema queries.
* Every success and error envelope is JSON-serializable through
  `model_dump(mode="json")`, including Pydantic validation contexts.
* Query length and parse depth are bounded before recursive parsing; forged
  plan ids are rejected when a plan is validated or deserialized.
* Evaluated table plans accept `SortNode`; a sort in a scalar formula plan is
  still rejected as an unsupported sequence. Formula criteria masks wrap leaf
  comparisons in `IFERROR(...,0)` so Excel error cells match the evaluator.
* Phase 3 chart plans bypass formula generation and recalculation validation.
  `data["execution"]["chart"]` carries `ChartArtifact` metadata whose sheet name,
  anchor, row count and series count match the helper worksheet written by the
  safe writer. The helper is replaced only when its provenance property, in-sheet
  marker and header row all identify a generated chart helper; a genuine user
  worksheet is preserved and the write fails safely. Phase gating still returns
  `unsupported` from the orchestration layer before any workbook is opened.
* Phase 4 pivot plans likewise bypass formula generation and recalculation.
  `data["execution"]["pivot"]` carries `PivotArtifact` placement, counts and
  hashes matching the generated helper worksheet and the versioned
  `PivotRecipe` sidecar. The writer records provenance on both files, holds an
  advisory lock for the output pair, journals interrupted commits, and restores
  or quarantines artifacts under defined recovery rules.

See [`CHECKPOINT_H.md`](CHECKPOINT_H.md) for the approved facade,
[`STEP8_1_HARDENING.md`](STEP8_1_HARDENING.md) for the post-approval fixes,
[`CHECKPOINT_3A.md`](CHECKPOINT_3A.md) for the historical Phase 3A
implementation map, superseded by Phase 3B for current chart scope, and
[`PHASE4_STATIC_PIVOTS.md`](PHASE4_STATIC_PIVOTS.md) for the shipped Phase 4
static-pivot contract and verification evidence.

## Contracts (Step 1, exercised by Steps 2-4)

* `workbook.py` — `HeaderConfig` (1-based rows), `ColumnMeta` (header path,
  structural key, canonical derived `header_key`, flags), `SheetMeta`,
  `WorkbookSchema` (reliability + warnings).
* `nlu.py` — phase-tagged `Intent` (incl. `filter_rows`), `NegationScope`,
  `ModifierSpec`, `ConditionSpec` (multiple filters preserved as evidence),
  `SortSpec` (direction + limit), `ChartKind`, `ChartSpec`, `NLUResult.chart`,
  `ResolutionTrace`, `ConfidenceReport`, `NLUOutcome`.
* `plan.py` — complete Phase 1–4 AST vocabulary, `validate_phase`,
  deterministic `content_hash`.
* `dialogue.py` — exact HITL clarification payload, quick replies and immutable
  session-state contracts; no resume engine is implemented at this baseline.
* `execution.py` — `WritePolicy`-aware results, `FidelityReport`,
  `SourceIntegrityReport`, audit entries, `ChartData`/`ChartSeries`,
  `ChartArtifact`, `PivotData`, `PivotRecipe` and `PivotArtifact`.
* `api.py` — one response envelope: `ok`, `clarification_required`,
  `unsupported`, `error`.
* `training.py` — versioned `IntentModelMetadata`, `IntentEvaluationReport`,
  `ProbeEvaluation` and `CrossValidationMetrics` with hash/seed provenance.

## Review checkpoints

| Checkpoint | Scope |
|---|---|
| **A** | Contracts and AST vocabulary — **approved** |
| **B** | Workbook loading, header resolution and schema extraction — **approved** |
| **C** | Preprocessing and rule engine — **approved** |
| D | Semantic model evaluation - **approved** |
| E | Confidence orchestration and clarification payloads - **approved and locked** |
| F | Planner AST semantics - **complete; this checkpoint** |
| G | Formula engine and write safety - Step 7, complete and approved |
| H | End-to-end and performance - Step 8, complete and approved |
| H.1 | Response contract and reliability hardening - Step 8.1, complete |
| 3A | Deterministic static bar/column/line charts - historical implementation checkpoint; superseded by 3B |
| 3B | Deterministic static bar/column/line/pie/doughnut/area charts - complete; committed at `4de2349b52de969ba0eb8238823e063ee9f2506f` |
| 4 | Deterministic static summary-table pivots plus a versioned `PivotRecipe` - complete; committed at `f48bfa500769206f69c45fa098caf508c894ee9f` with follow-up `d19c96145ae510b3976199c482c2c827a228d573` |
