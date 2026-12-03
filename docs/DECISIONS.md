# Design Decisions

This record captures decisions that constrain the implementation. Each entry
states the decision, the reasoning, and the consequences. Decisions are not
changed silently: a later change requires a new entry that supersedes the old
one.

---

## D-001 — Backend-first, Streamlit deferred

**Decision.** All logic lives in `backend/excel_assistant/`. The Streamlit UI is
Phase 9. No FastAPI service is introduced.

**Reason.** The pipeline is a library; a UI is a consumer. Building the UI last
keeps the contracts honest and testable without a server. A local desktop/web
UI does not need an HTTP layer for a single-user offline tool.

**Consequence.** Every capability must be reachable through Python APIs and the
CLI. Nothing may depend on request/session state held by a web framework.

---

## D-002 — Approved dependency set only

**Decision.** Runtime dependencies: pandas, NumPy, openpyxl, spaCy,
scikit-learn, sentence-transformers, Pydantic v2, joblib. Python `re` for
pattern parsing. pytest for tests. Streamlit only for Phase 9.

**Reason.** Each dependency has a named job. `rapidfuzz` is retained as an
optional accelerator for fuzzy header matching but must never be required for
correctness: the fuzzy stage has a pure-Python fallback.

**Consequence.** No LLM client, no HTTP client, no cloud SDK, no database
driver. Adding a dependency requires explicit approval.

---

## D-003 — LLM integration disabled

**Decision.** `llm/base.py` defines `LLMProvider` and ships only
`DisabledLLMProvider`, which returns `is_available() == False` and raises
`LLMDisabledError` on use. It imports no client library and performs no I/O.

**Reason.** The product promise is offline operation and deterministic
behaviour. An optional LLM hook exists so a future phase can add a provider
without reshaping the pipeline, but until then any accidental call must fail
loudly rather than silently reach the network.

**Consequence.** `nlu` must be fully functional without an LLM. Tests assert
the stub never becomes available and that importing the package does not pull
in network-capable ML libraries.

---

## D-004 — Offline-first model policy

**Decision.** `excel_assistant/__init__.py` installs
`HF_HUB_OFFLINE=1`, `TRANSFORMERS_OFFLINE=1`, `HF_HUB_DISABLE_TELEMETRY=1`,
`HF_HUB_DISABLE_IMPLICIT_TOKEN=1` and `TOKENIZERS_PARALLELISM=false` with
`setdefault` *before* any ML import. Model provisioning is a separate setup
action; sentence-transformers is loaded with `local_files_only=True`.

**Reason.** A query must never block on a download, and an air-gapped machine
must behave identically to a connected one. `setdefault` allows an explicit
administrator provisioning command to opt out without weakening the default.

**Consequence.** Missing models raise `ModelUnavailableError`, which the
pipeline converts into a capability downgrade, not a crash. The capability
report distinguishes *library installed* from *model present locally*.

---

## D-005 — Degradation ladder: degrade recall, never precision

**Decision.** Five levels:

| Level | Available layers |
|---|---|
| L0 | Rules + spaCy + sentence-transformers |
| L1 | Rules + spaCy + TF-IDF |
| L2 | Rules + spaCy tokenizer only (no vectors) |
| L3 | Rules + regex |
| L4 | Rules only |

The capability report is consulted before the confidence gate. A low score
produced by a degraded layer produces a clarification, never a guess.

**Reason.** Losing a model must reduce how many phrasings are understood, not
how trustworthy an accepted answer is.

**Consequence.** No component may treat "semantic model missing" as a reason to
relax thresholds.

---

## D-006 — Column identity is structural, not textual

**Decision.** A column is identified by `workbook_id` + `sheet name` +
`column letter` (`"Employees!C"`), with the fully-qualified display form
`Workbook:Sheet!Letter`. Header text is metadata, never identity.

**Reason.** Duplicate headers, empty headers and merged cells are legal in
Excel. Resolving "Sales" by first textual match silently picks the wrong
column. Structural keys survive duplicate names.

**Consequence.** Resolution always returns *all* candidates with scores and a
trace; more than one accepted candidate is an ambiguity that requires a
clarification. `WorkbookSchema` rejects duplicate column keys.

---

## D-007 — Header configuration is explicit and auditable

**Decision.** `HeaderConfig(start_row, row_count, mode, fill_forward_merged)`
supports 1..20 header rows. `start_row` is **1-based**, matching Excel and
`openpyxl`. `ColumnMeta` records `header_path`, `header_original`,
`header_normalized`, a derived `header_key`, `column_letter`, `data_type`,
`is_merged`, `is_empty_header`, `fill_forward_applied` and sample values.

**Reason.** Single-row is the common case, but multi-row and merged headers are
widespread. Fixing the contract now avoids a breaking change in Step 2.
Preserving the original text alongside the normalized form is required for
honest messages and for writing formulas that reference real headers.

**Consequence.** `HeaderConfig` rejects inconsistent combinations (one row with
a multi-row mode, or multiple rows with `single`). Structure that cannot be
interpreted reliably sets `WorkbookSchema.is_reliable = False` with structured
warnings instead of guessing.

---

## D-008 — Negation is scoped, not a boolean

**Decision.** `NegationScope` has three values: `operation`, `predicate` and
`value`. `ModifierSpec` refuses to be `negated` without a scope.

**Reason.** "Don't calculate the average" (operation), "exclude IT employees"
(predicate) and "employees not in IT" (value-level membership) are different
requests. Collapsing them into one flag produces wrong filters.

**Consequence.** Preprocessing must never strip `not`, `no`, `without`,
`excluding`, `except`, `neither`, `less than` or `greater than`. Dedicated
tests cover each scope. NLU preserves every filter predicate as a
`ConditionSpec` (including its field span and negation scope), so multi-filter
requests survive as evidence; the planner translates them into executable
conditions, and the executor never sees the query text. Filter conditions
distinguish scalar operators from membership (`in` / `not_in`) so negated
membership is not collapsed into inequality.

---

## D-009 — Five independent confidence dimensions

**Decision.** `ConfidenceReport` carries `intent`, `entity_resolution`,
`schema_validity`, `required_parameters` and `ambiguity`, plus
`intent_top_two_gap`. Thresholds live only in `ConfidenceConfig` and are
environment-overridable.

**Reason.** A single blended score hides which stage failed and cannot be
calibrated. Separate dimensions let each stage contribute its own evidence and
let the orchestrator explain a clarification.

**Consequence.** No hard-coded threshold anywhere else. Defaults are 0.80
intent, 0.10 top-two gap, 0.95 rule short-circuit, 0.85 entity. Values are
tuned against the labelled validation set, not by intuition. `ambiguity` is
inverted (0 is good) and is validated by the orchestrator, not compared
directly to `intent_threshold`.

---

## D-010 — Clarification contract is stable

**Decision.** The clarification payload is exactly
`{session_id, status: "clarification_required", message, quick_replies:
[{label, value}], allow_free_text: true}`, with `kind` and `context` as
additional optional diagnostics.

**Reason.** The UI and tests need one wire format, and a clarification must
always be answerable — either by clicking or by typing.

**Consequence.** `AssistantResponse` rejects a clarification that offers
neither quick replies nor free text. Sessions store a `PendingClarification`
with the original query and options so a reply can resume the exact request.

---

## D-011 — Versioned AST is the only executable artefact

**Decision.** `OperationPlan` is a Pydantic discriminated union covering both
Phase 1 nodes (`scan`, `filter`, `aggregate`, `sort`, `emit`, `write`) and the
declared future nodes (`lookup`, `join`, `chart`, `pivot`). It carries
`schema_version`, unique node ids, validated references and a deterministic
`content_hash()`.

**Reason.** Declaring the full vocabulary now prevents structural churn later.
Validating references and hashing content gives the audit trail something
immutable to record.

**Consequence.** `validate_phase(plan, current_phase)` raises
`UnsupportedOperationError` with operation and required phase when a plan needs
a later phase. The planner never writes to disk; the executor never sees the
query.

---

## D-012 — Formula compatibility profile

**Decision.** `FormulaConfig.compatibility` is `modern` or `legacy`.
`MINIFS`/`MAXIFS` require a modern profile; for a legacy profile the planner
must choose an explicitly supported alternative or respond with a structured
unsupported message.

**Reason.** `MINIFS`/`MAXIFS` need Excel 2016+. Silently emitting them for an
older target would produce `#NAME?`.

**Consequence.** The profile is part of the generation input, and the formula
explanation records which profile was used. Eligible legacy `SUMPRODUCT` mask
formulas also carry `requires_legacy_array_entry`; the writer uses that flag to
store a single-cell array formula so legacy Excel evaluates the mask
elementwise instead of through implicit intersection.

---

## D-013 — Write policy is user-driven

**Decision.** `WritePolicy` is `copy_only` (default), `in_place_with_backup`
or `in_place`. In-place writes require explicit opt-in, create a timestamped
backup and use an atomic replace; a locked file raises `WorkbookLockedError`.

**Reason.** Destroying a source workbook is unacceptable. The default must be
safe without the user reading documentation.

**Consequence.** The default output is `<original>_assistant.xlsx` (suffix from
`WriteConfig`). Results and the audit trail go to the `Assistant Results`
sheet. `.xlsm` keeps `keep_vba=True` and its extension; legacy `.xls` is
rejected with `UnsupportedWorkbookFormatError`.

---

## D-014 — Fidelity and integrity are reported, not hidden

**Decision.** `FidelityReport` is computed from an XLSX ZIP part scan before
writing (`xl/charts/`, `xl/vbaProject.bin`, `xl/pivotCache/`,
`xl/externalLinks/`, `xl/drawings/`, `xl/signatures/`, slicers, ActiveX).
`SourceIntegrityReport` lists formula cells that have no cached value when read
with `data_only=True`.

**Reason.** `openpyxl` cannot preserve everything and cannot calculate. Users
must learn this before generation, and a formula cell with no cached value must
never be coerced to zero.

**Consequence.** Fidelity findings are informational preflight warnings. An
uncached source formula triggers a clarification offering "re-save in Excel",
"proceed as blank" or "abort". See `FIDELITY_LIMITATIONS.md`.

---

## D-015 — Generated content is never trusted blindly

**Decision.** Before writing, every generated cell is classified as formula,
number, boolean, date, or text. Text beginning with `=`, `+`, `-`, `@`, tab or
carriage return is stored as text via an explicit text type, never as a
formula. Formula strings must start with `=` and are linted for balanced
parentheses, known functions, arity and reference validity.

**Reason.** Excel formula injection is a real risk whenever text from a
workbook or a user is written into a cell. Linting catches malformed output
before it reaches the file.

**Consequence.** The executor owns the escape/typing policy. Formula
specifications cannot smuggle a non-formula payload into the formula field.

---

## D-016 — Independent computation, honest wording

**Decision.** Every written formula is paired with an independent pandas
computation. `IndependentValue` is tagged `engine = "pandas-independent"`.
Comparisons use configured `rtol`/`atol`. `ExecutionResult` reports
`recalc_state = "pending"` and the workbook is saved with
`fullCalcOnLoad = True`.

**Reason.** `openpyxl` does not evaluate formulas. Claiming a value came from
Excel would be false. Guaranteed correctness applies to the formula text, the
independently computed value and the natural-language answer — not to Excel's
engine, which runs when the user opens the file.

**Consequence.** Validation compares pandas against pandas-derived expectations
and checks formula structure; it never claims to have executed Excel. Empty
cells, `NaN` and division by zero are handled explicitly and reported.

---

## D-017 — Phase 4 pivots are static summaries

**Status.** Accepted and implemented in Phase 4; the shipped record is
[`PHASE4_STATIC_PIVOTS.md`](PHASE4_STATIC_PIVOTS.md).

**Decision.** Phase 4 emits a static summary table plus a versioned
`PivotRecipe` JSON. Native PivotTables, slicers, timelines and refresh are out
of scope. No native pivot backend is implemented or invoked.

**Reason.** `openpyxl` cannot create native PivotTables. A static summary with
shared aggregate semantics is correct and reviewable; a half-created pivot
object is not.

**Consequence.** Aggregations reuse Phase 1 semantics, totals are computed from
unrounded data, a grand-total cross-check is mandatory, output is deterministic
(hashed), cell output is capped (~50,000) and every artefact is labelled
"static summary".

---

## D-018 — Typed errors, no broad swallowing

**Decision.** All failures derive from `ExcelAssistantError` with a stable
`code`, human `message` and `details`. Callers catch the specific type they can
handle.

**Reason.** Silent `except Exception` blocks hide corruption and make
debugging impossible. Stable codes give the UI and tests something to assert.

**Consequence.** `pytest` includes error-path tests for every public boundary.
Unexpected exceptions propagate and surface as a bug, not a friendly message.

---

## D-019 — Training is offline and reproducible

**Decision.** Intent classification is rules-first, then TF-IDF + logistic
regression, with MiniLM embeddings + logistic regression as an optional
semantic path. Artefacts are joblib files in `backend/models/` (git-ignored)
with a recorded seed, config hash and dataset hash. Evaluation reports go to
`backend/reports/`.

**Reason.** A query must not train or tune anything. Reproducibility requires
recording exactly which data and configuration produced a model.

**Consequence.** Retraining is an explicit command. The confidence thresholds
are calibrated from a cross-validated sweep stored in configuration, not chosen
ad hoc.

---

## D-020 — Architecture guards are executable

**Decision.** An architecture test asserts that `execution/` never imports
`nlu/`, that importing the package stays light, and that offline defaults are
installed even when the environment does not set them.

**Reason.** A documented invariant that is not tested decays. These three
guards protect the most important separations in the design.

**Consequence.** Violating a guard fails CI before it reaches a user.

---

## D-021 — Workbook identity is content-derived; extraction is read-only

**Decision.** Schema extraction validates the extension and the OOXML
container, streams a SHA-256 digest, and opens two non-writing views: formulas
(`data_only=False`) and cached values (`data_only=True`). `workbook_id` is
derived from the first 32 hex characters of the digest; `workbook_hash` stores
the full digest.

**Reason.** Paths and mtimes are unstable and do not identify content.
Structural identities must survive renaming and must change when the workbook
changes. Opening twice is required because `data_only=True` discards formula
text while `data_only=False` does not expose cached results.

**Consequence.** `.xlsm` extraction does not load the VBA blob; a later writer
opens the file with `keep_vba=True`. Encrypted OOXML is detected by the OLE2
signature and rejected before openpyxl attempts to parse it. Corrupt, incomplete
and unreadable files map to specific typed errors.

---

## D-022 — Header geometry is preserved, never guessed

**Decision.** `HeaderConfig` selects the header rows explicitly. Excel's merged
anchors are propagated across the header intersection by default
(`fill_forward_merged=True`); the propagation is recorded per column through
`is_merged` and `fill_forward_applied`. A repeated header level is collapsed
only when merge fill-forward actually produced it; genuine repeats are
preserved. Empty headers stay empty and are addressable by column letter.
Multi-row headers are assembled either as a flat string or as a hierarchical
path.

**Reason.** Merged and multi-row headers are common, and reconstructing them
from formatting would be a guess. Preserving the configured geometry keeps
formula references and user-facing explanations honest.

**Consequence.** Disabling fill-forward is allowed but produces a structured
warning wherever spanned cells actually become empty. A merge anchored above
the configured header is also explained rather than silently dropped. Advanced
reconstruction heuristics remain a future capability; the contract already
supports richer paths.

---

## D-023 — Reliability is reserved for structural failures

**Decision.** A worksheet is unreliable only when it has an ERROR-severity
warning: no header detected where data exists, or a header range outside the
worksheet. Duplicate headers, empty headers, mixed types, uncached formulas,
Excel errors and blank rows/columns are WARNING/INFO diagnostics. The workbook
cannot be reliable while any worksheet is unreliable; the contract enforces
that invariant.

**Reason.** Treating every ambiguity as unreliability would block usable
workbooks and encourage guessing. Treating structural failures as warnings
would let the pipeline operate on a schema it does not actually understand.

**Consequence.** Ambiguous but well-formed schemas proceed to entity
resolution, where multiple candidates trigger clarification. No component may
downgrade an ERROR to a warning to make extraction succeed.

---

## D-024 — Unknown values stay unknown

**Decision.** A formula cell without a cached value is structural content but
has an unknown type and value; it is never coerced to `0`. Excel error values
(`#DIV/0!`, `#N/A`, ...) are classified as `unknown`, never as text, and are
reported with the `excel-error-values` warning. Cached formula values are used
for type inference and samples when present.

**Reason.** `openpyxl` does not calculate formulas, and `None` from
`data_only=True` means "not cached", not "empty". Silently substituting zero or
text would corrupt every downstream aggregate and answer.

**Consequence.** The schema exposes the uncertainty so later stages can warn,
clarify or refuse. Fidelity/integrity reporting in the execution phase reuses
the same rule.

---

## D-025 — One normalization implementation, two consumers

**Decision.** `cell_text`, `normalize_header`, path formatting and canonical
header keys live in `excel_assistant.normalization`. The schema contract uses
them to derive `header_key`; the workbook extractor uses them to derive
`header_normalized`. `workbook/normalization.py` remains a stable re-export.

**Reason.** If the contract and extractor normalize differently,
`columns_by_header_key()` silently misses columns. A shared pure module avoids a
schemas → workbook import cycle while keeping one definition.

**Consequence.** `header_key` joins normalized path levels with `|`
(`"sales|q1"`); lookups accept display (`"Sales | Q1"`), normalized
(`"sales | q1"`) and key forms. Header text is still display metadata, never
column identity.

---

## D-026 — Hidden sheets are included; chart sheets are not worksheets

**Decision.** All worksheets are extracted, including hidden and very-hidden
ones, with an INFO warning. Chart sheets are skipped with an INFO workbook
warning. A chart sheet that openpyxl cannot parse because of a missing drawing
relationship is surfaced as `WorkbookStructureError`.

**Reason.** Hidden sheets can hold source data and must not disappear from the
schema. A chart sheet has no cell grid, so pretending it is a worksheet would
create unusable column identities. A library `AttributeError` is not an
acceptable user-facing failure.

**Consequence.** Resolution later may prefer visible sheets but must not assume
they are the only data. The typed chart-sheet error tells the user how to
re-save the workbook.

---

## D-027 — Preprocessing preserves cues and maps back to raw text

**Decision.** Preprocessing lowercases for matching, folds typographic
characters, expands contractions into full tokens and collapses whitespace.
It never removes stopwords, punctuation or negation words. Every token carries
the raw-query span it came from, and `PreprocessedQuery.original_span()` /
`original_text()` map any normalized span back to the user's wording. Blank or
non-string input raises `EmptyQueryError`.

**Reason.** Negation and comparison are usually carried by stopwords (`not`,
`no`, `without`, `than`). A tokenizer that drops stopwords silently changes
meaning. Span mapping keeps every downstream evidence item auditable.

**Consequence.** `Token.text` can contain a space when a contraction expands
(`"don't"` -> `"do not"`); `original_text` still returns the original
contraction. No later stage re-tokenizes the raw string.

---

## D-028 — Comparison idioms are not negation cues

**Decision.** `no less than`, `not less than`, `no more than`, `not more than`,
`no greater than`, `at least` and `at most` are recorded as comparison phrases
with canonical `gte`/`lte` operators. They are excluded from negation markers,
as are `not only` and `no. of`.

**Reason.** Treating "not less than 50000" as the negation of `lt 50000` invites
double inversion and makes the result depend on evaluation order. Direct
canonicalisation is simpler, reviewable and testable.

**Consequence.** Negation markers and comparison phrases are separate evidence
streams. A phrase may be one or the other, never both.

---

## D-029 — Canonical negation forms are fixed by contract

**Decision.** Surface negation is normalised into exactly four forms:

* scalar inequality -> `neq`
* membership exclusion -> `not_in`
* negated bounded predicate -> `between` with leaf `negated=True` and
  `scope=predicate`
* negated compound -> `ConditionGroup` with `negated=True`

A leaf condition sets `negated=True` only for `between`. Scalar and membership
negation never use the leaf flag. `NLUResult.conditions` and
`NLUResult.condition_group` are mutually exclusive.

**Reason.** One canonical representation per meaning prevents the planner from
having to reason about equivalent spellings, and prevents double negation during
planning.

**Consequence.** `is not`, `isn't`, `!=`, `not in`, `neither ... nor`,
`excluding` and `not (...)` all lower to these forms before planning. Later
layers may add evidence but may not introduce a fifth representation.

---

## D-030 — Missing information becomes evidence, not invention

**Decision.** A condition requires an explicit field and operator. Value-only
patterns (`employees who are not in Sales`, `employees making 50k or more`) keep
their value evidence and emit `unresolved-filter-field`. Missing-value phrases
(`with no manager`, `staff without a manager`) keep the field evidence and emit
`missing-value-filter` because Phase 1 has no null operator. An exclusion that
could apply to several fields emits `ambiguous-exclusion-field`. Sheet phrases
are never parsed as membership filters.

**Reason.** Workbook-aware resolution is the only component that can choose a
column safely. Guessing here would produce a filter that looks valid but targets
the wrong data.

**Consequence.** Incomplete filters reach planning as evidence plus warnings and
are expected to trigger clarification in Step 5. They are never executed with a
speculative column.

---

## D-031 — Intent selection is dominance-based and Phase 1 operations compose

**Decision.** Rule matches produce confidence-ranked intent candidates. Selection
is `formula write` > future-phase intent > `schema query` > best Phase 1
candidate. Aggregate, filter and sort evidence compose in one `NLUResult`.
Unsupported aggregates return `Intent.UNKNOWN` with an `unsupported-aggregate`
warning. Rule ids are unique and retained in `RuleInterpretation`.

**Reason.** Real requests combine operations ("filter, sort and sum"), so a
single exclusive label would discard valid evidence. Explicit dominance stops a
generic verb from overriding a strong structural request.

**Consequence.** "sum salary sorted descending" is an `AGGREGATE` that retains a
direction-only sort. "median salary" is `UNKNOWN`, never silently mapped to
`AVERAGE`. No confidence gate runs in this layer; Step 5 decides whether the
evidence is sufficient.

---

## D-032 — Step 3 stops at the deterministic rules layer

**Decision.** Step 3 introduces no semantic/ML classification, no model
fallback, no final confidence gate and no clarification payloads. Every result
is tagged `NLULayer.RULES`, and ambiguity is expressed as structured warning
strings plus candidate evidence.

**Reason.** Checkpoint C must be deterministic and inspectable. Semantic
evaluation is Checkpoint D, and confidence orchestration is Checkpoint E.

**Consequence.** Ambiguous queries return evidence and warnings rather than a
decision. Later layers may add candidates and scores, but they must not bypass
the canonical negation forms or invent missing fields.

---

## D-033 - Step 4 evaluates two offline semantic backends without changing the query path

**Decision.** `excel_assistant.training` provides TF-IDF + logistic regression
and optional sentence-transformer embeddings + logistic regression. Both are
trained only through an explicit CLI call or public function. `interpret_query`
continues to return rules-only results; no model is selected, loaded or scored
during a query in Step 4.

**Reason.** Checkpoint D must establish model quality before Step 5 introduces
confidence orchestration. Keeping the query path untouched preserves the
deterministic evidence recorded at Checkpoint C.

**Consequence.** Model outputs cannot affect an AST, clarification or write
decision yet. Step 5 may consume them as candidates under an explicit confidence
policy; it cannot retroactively change the canonical NLU forms.

---

## D-034 - Training and probe sets are separate, committed and balanced

**Decision.** `data/intent_training.jsonl` holds 450 template-generated queries
(50 per intent). `data/intent_probe.jsonl` holds 72 handcrafted paraphrases
(8 per intent) with no text overlap. Duplicate text, unknown labels and labels
with fewer than two examples are rejected at load time. Reports show both the
stratified held-out score and the probe score.

**Reason.** Template data alone produces high held-out accuracy while missing
natural paraphrases. Reporting only that number would overstate readiness.

**Consequence.** The observed held-out/probe gap is recorded openly in
Checkpoint D. The probe set is never fitted or used for hyperparameter
selection; it is a fixed evaluation slice.

---

## D-035 - Training and inference share one normalization function

**Decision.** Both classifiers call `preprocess_query(text).normalized`, the
same function used by the rule layer. Comparison tokens (`<=`, `>=`, `<`, `>`,
`!=`) are preserved by the vectorizer token pattern.

**Reason.** Any independent text-cleaning path would allow training/inference
drift and could silently remove negation or comparison evidence.

**Consequence.** A model cannot learn from text it will never see at inference.
Negation cues remain visible to both lexical and semantic layers.

---

## D-036 - TF-IDF combines word and character features

**Decision.** The TF-IDF vectorizer is a `FeatureUnion` of word 1–2 grams and
`char_wb` character 3–5 grams with sublinear term frequency. With 360 training
examples, this raised probe accuracy from 62.5% (word only) to 69.4%.

**Reason.** Word features capture intent keywords; character features survive
morphological variation such as `summarise`/`summarize` and `totals`/`total`.

**Consequence.** The artefact is larger than a word-only model but still a few
hundred kilobytes and loads without any external model file.

---

## D-037 - Artefacts are versioned, fingerprinted and mismatch-checked

**Decision.** Joblib artefacts store `artifact_version`, metadata and the
estimator. Metadata carries dataset hash, configuration hash, seed, labels,
class distribution and library versions. Evaluation rejects an artefact when
the dataset fingerprint or configuration hash no longer matches. The
sentence-transformer itself is never pickled; only the linear classifier is
stored, and the local embedder is injected on load.

**Reason.** A model trained on different data or hyperparameters must not be
silently scored or reused as if it were current.

**Consequence.** Stale artefacts fail with `ModelArtifactError` and explicit
expected/actual hashes instead of producing misleading metrics.

---

## D-038 - Training commands are explicit and artefacts are generated locally

**Decision.** `train-intent` and `evaluate-intent` are opt-in CLI commands with
`--no-cv` and `--no-persist` controls. Generated files live under
`backend/models/` and `backend/reports/` and remain git-ignored; the datasets,
code and contracts are committed.

**Reason.** Startup must stay cheap and offline, and binary artefacts should be
rebuildable from committed data with a recorded seed instead of versioned as
source.

**Consequence.** A fresh checkout trains locally with no network. Checkpoint D
records the commands, hashes and metrics needed to reproduce the reported
scores.

---

## D-039 - Raw logistic-regression probabilities are not confidence

**Decision.** The semantic fallback never exposes a raw classifier probability
as a confidence score. A single temperature is fitted on the stratified
held-out split by grid-search negative log-likelihood; only the scaled score is
stored in `ModelPrediction.calibrated_confidence`. Full raw and calibrated
reliability diagrams (ECE, MCE, Brier, accuracy, equal-width bins) are written to
`backend/models/intent_calibration.json` for both held-out and disjoint probe
slices.

**Reason.** Raw TF-IDF probabilities have held-out ECE 0.226 and probe ECE 0.194;
raw embedding probabilities have 0.218 and 0.164. They are visibly
miscalibrated, especially on paraphrases. Temperature scaling cuts held-out ECE
to 0.046 / 0.026 and probe ECE to 0.112 / 0.127 respectively.

**Consequence.** Threshold choices are expressed in calibrated units and remain
auditable. Probe ECE stays materially worse than held-out ECE, so a high
calibrated score is still not treated as proof of correctness.

---

## D-040 - Probe performance, not template performance, sets the policy

**Decision.** Band thresholds are `high=0.90`, `medium=0.70`, `reject=0.40`,
with a minimum top-two gap of `0.30`. At the high threshold the probe accuracy
is 100.0% at 47.2% coverage for TF-IDF and 90.4% at 72.2% coverage for the
embedding model. Step 4 held-out accuracy (91.1% / 95.6%) is recorded but is not
used to justify automatic execution.

**Reason.** The held-out slice comes from the same templates used for training;
it overstates generalisation. The probe set is disjoint and handcrafted. Its
imperfect high-band accuracy is direct evidence that a high score can still be
wrong.

**Consequence.** A high band changes the *type* of clarification and records a
stronger recommendation; it never produces a semantic-only `PROCEED`.

---

## D-041 - The semantic model is advisory and rules keep priority

**Decision.** `ConfidenceOrchestrator` consults the model only when rules leave a
query unresolved. A resolved rule at or above `intent_threshold` proceeds and
the model is not loaded. If rules and the model disagree, the band is
`CONFLICT`, the decision is `CLARIFY`, and the original rules intent is
preserved. The model cannot fill a missing column, filter value, operator or
aggregate; missing parameters always produce `MISSING_PARAMETER` clarification.

**Reason.** Deterministic evidence is reproducible and was approved at
Checkpoint C. A statistical prediction must not silently replace it or
manufacture parameters the user never supplied.

**Consequence.** High-confidence-but-incorrect predictions cannot override a
rule. Rules-only operation remains available by disabling semantic fallback or
by removing the local artefacts.

---

## D-042 - High confidence on a familiar template never authorises execution

**Decision.** Every semantic-origin result, including the high band, maps to
`CLARIFY` (or `REJECT` for low/unsupported cases). Only a deterministic rule can
produce `PROCEED`. A calibrated high band yields
`CONFIRM_INTERPRETATION` when parameters are complete and
`MISSING_PARAMETER` otherwise; both include an `advisory-only` reason.

**Reason.** The user requirement is explicit that high confidence on familiar
templates must not automatically mean a query is safe to execute. The embedding
high band is only 90.4% accurate on the probe set.

**Consequence.** A future planner can only act on rules-approved interpretations
or on a later, separately approved confirmation flow.

---

## D-043 - Future-phase gating cannot be unlocked by the model

**Decision.** Phase gating is applied to both the rules intent and the advisory
prediction. A phase-2/3/4 prediction is rejected with `UNSUPPORTED` even when the
model is highly confident, and original Step 3 warnings are preserved.

**Reason.** Phase capability is a product/configuration decision, not a
statistical inference. A model trained on all intent labels must not silently
enable unshipped capabilities.

**Consequence.** The `no future-phase execution` test suite covers both the
rules path and the model path.

---

## D-044 - Step 3 ambiguity and unresolved evidence survive the fallback

**Decision.** Ambiguities, `unresolved-filter-field`, `missing-value-filter`,
`multiple-aggregate-functions`, `operation-negated` and `unsupported-aggregate`
are absolute or clarifying gates. Even if the model agrees with the rules
intent and is highly calibrated, that evidence forces clarification and is
copied into `ConfidenceReport.notes`, the decision reasons and the wire
response.

**Reason.** Calibration measures intent-label accuracy; it says nothing about
whether a workbook column or filter value was actually resolved. Downgrading
this evidence would reintroduce guessing.

**Consequence.** An ambiguous filter field can never become an executable plan
through the semantic path.

---

## D-045 - Calibration and fallback artefacts are local, versioned and lazily loaded

**Decision.** `confidence/artifacts.py` stores a versioned bundle keyed by model
kind with model, dataset, config and model-byte hashes. `SemanticFallback`
imports ML libraries only when actually loading a model, uses
`local_files_only=True` for the transformer, verifies that the calibrated model
artefact still matches its recorded SHA-256, and raises `ModelUnavailableError`
/ `ModelArtifactError` when artefacts are missing or drifted. The orchestrator
converts those typed errors to a rules-only clarification.

**Reason.** Queries must stay offline and cheap. Missing or mismatched
artefacts must reduce confidence, not trigger downloads or hidden defaults.

**Consequence.** Architecture tests block network access and assert that
importing `excel_assistant.confidence` loads none of the heavy ML libraries.

---

## D-046 - Planning is a pure evidence-to-AST transformation

**Decision.** `OperationPlanner` accepts only a `ConfidenceDecision`,
`WorkbookSchema` and `AppConfig`. It never calls `interpret_query`, preprocesses
the raw query, extracts new entities, opens a workbook or generates formula text.
Its only product is a `PlanningOutcome`.

**Reason.** Re-reading natural language in the planner would create a second
interpreter that could disagree with Step 3 and bypass confidence decisions.
The checked checkpoint requires that natural-language interpretation remain in
the frozen NLU layer.

**Consequence.** Architecture tests forbid NLU implementation, execution,
formula, workbook-writer, file-write and network imports from `planning/`, and
forbid formula-string literals or a private AST vocabulary there.

---

## D-047 - Only a rules-origin `PROCEED` can authorise a plan

**Decision.** Planning requires `Decision.PROCEED`,
`ConfidenceSource.RULES` and `model_prediction is None`. Any semantic-origin
decision, clarification, rejection, conflict or Step 3/5 blocker produces a
typed rejection with no plan.

**Reason.** A calibrated model score is advisory, not an execution token. A
familiar template can still contain an unresolved field, a negated operation or
a future-phase intent.

**Consequence.** A forced decision cannot smuggle semantic evidence into the
AST; even with a fabricated `PROCEED`, blocked warnings and phase gates are
rechecked by the planner and validator.

---

## D-048 - The validator is independent and never repairs a plan

**Decision.** `validate_plan()` checks contracts, node order, reachability,
single-sheet field scope, bounded A1 ranges, field/header identity, literal and
operator types, references, terminal nodes, write shape, schema version and
reliability, `BETWEEN`/date validity and phase scope. On success it issues a
frozen `ValidatedPlan` wrapping the same immutable AST; on failure it raises a
typed `PlanningError`. It never substitutes a field, operator, value, target or
node.

**Reason.** Silent repair would make the plan different from the evidence that
was approved and would hide the original ambiguity or invalidity.

**Consequence.** Rejected outcomes carry `plan=None`, stable reasons, original
warnings and resolution traces. Canonical deserialization likewise refuses
unknown, missing or coerced fields and must pass through this same gate before
returning a token.

---

## D-049 - Field resolution is staged, deterministic and ambiguity-preserving

**Decision.** Entities resolve through existing Step 3 resolutions, exact
structural keys, normalized headers, configured aliases and a bounded fuzzy
header score. Semantic candidates are never used. Ties at the earliest stage are
`ambiguous-field` rejections with all candidates, not first-match selections.

**Reason.** Workbook structure is the authority for column identity. Choosing
the first duplicate header would be guessing; using a semantic guess would
contradict the frozen Step 5 rules-first policy.

**Consequence.** Resolution traces are carried in `PlanningOutcome`, and low
entity confidence is still gated by the unchanged Step 5
`entity_threshold`.

---

## D-050 - Predicate shape and negation are preserved in the AST

**Decision.** Translation copies `ConditionSpec`/`ConditionGroup` operators,
values and bounds. `neq` stays scalar inequality, `not_in` stays membership
exclusion, a negated `between` becomes a negated `FilterGroup` around the
unchanged leaf, and nested AND/OR groups retain their structure. The AST has no
leaf negation flag and no implicit De Morgan rewrite.

**Reason.** Canonical Step 3 negation forms exist so that semantically different
requests do not collapse into one ambiguous flag. Rewriting them in Step 6 would
lose that evidence.

**Consequence.** Planner and integration tests assert exact operators, bounds,
group shape and negation flags. Formula generation is deferred to Step 7, so no
formula text exists in a Step 6 plan.

---

## D-051 - Future operations stay blocked and no execution facade is shipped

**Decision.** Step 6 uses the existing Step 1 AST vocabulary and adds no node
kinds. `LOOKUP`, `CHART`, `PIVOT`, `JOIN`, unsupported Phase 1 intents and future
phase nodes are rejected. No `pipeline.py`, executor, formula emitter or API
endpoint was added.

**Reason.** A partial executor or placeholder pipeline would blur the boundary
between a validated plan and an executed workbook operation, and would let a
future phase appear available before it is implemented and tested.

**Consequence.** Validation gates future nodes independently of configuration,
and existing architecture guards still forbid a placeholder pipeline. Step 7
must consume only `ValidatedPlan` tokens through the execution admission helpers.
This decision governed Step 6; later phases admit Phase 2 lookups/joins, Phase 3
charts and Phase 4 static pivots only through the same validated hand-off.

---

## D-052 - A validated token is the only execution hand-off

**Decision.** `ValidatedPlan` is the sole type accepted at the execution
boundary. `validate_plan()` is its only legitimate issuer, using a module-private
token. `require_validated_plan()` and `validated_plan_from_outcome()` reject raw
`OperationPlan` objects, dictionaries and look-alikes. `deserialize_plan()` takes
`config` and `schema`, runs the full validator and returns only a token.

**Reason.** The original audit found that a serialized plan could re-enter as a
Phase 2 AST and that a raw dictionary could be coerced into a plan. An untyped
hand-off would let an executor run an AST that never passed the independent gate.

**Consequence.** Future execution code has no raw-AST entry point; architecture
tests forbid raw `OperationPlan` parameters in `execution/` and assert that the
boundary helper rejects unvalidated values. The token is best-effort Python
encapsulation, not a hostile-code security boundary.

---

## D-053 - Plan identity and traces are AST-local and request-local

**Decision.** `plan_id` is derived from canonical AST content
(`{schema_version, nodes}`) and is identical to the AST content hash prefix.
Query text, intent, workbook metadata and phase remain provenance only. Planner
resolution traces are request-local and are preserved in both planned and
rejected outcomes; no planner instance carries traces between requests.

**Reason.** The original audit found that plans differing only by a filter value
shared an id, and that a shared planner leaked traces across requests. Both
defects would corrupt auditability without changing the executed AST.

**Consequence.** Content changes always change identity, identical ASTs have
stable identity across queries and hash seeds, and concurrent calls on one
planner cannot contaminate each other's rejection explanations.

---

## D-054 - Step 7 is an additive, validated-plan-only execution layer

**Decision.** Step 7 adds a formula emitter and linter, a pandas-independent
evaluator, read-only preflight scanners, a single safe writer and an execution
orchestrator. It adds no `pipeline.py`, CLI command, HTTP endpoint or new AST
node. Every public execution entry point calls `require_validated_plan()` or
`validated_plan_from_outcome()`; formula generation, evaluation and preflight
never write, and only `execution/writer.py` mutates workbook files.

**Reason.** Steps 0–6 are frozen and already define the only safe hand-off. A
facade or a second natural-language interpretation path would recreate the
ambiguous boundary that Step 6 deliberately removed. Keeping writes in one
module also makes copy-only defaults, backups, atomic replacement and injection
escaping auditable.

**Consequence.** A raw plan, dictionary or look-alike cannot reach formula
generation or a workbook. Written formulas, independent values and recalculation
state remain separate facts; `fullCalcOnLoad` is set, but the backend never
claims Excel calculated anything. Fidelity and source-integrity findings are
reported as warnings before the write, and uncached formula cells remain unknown
rather than becoming zero.

---

## D-055 - Step 8 ships one real end-to-end facade, not a second pipeline

**Decision.** Step 8 adds `excel_assistant.pipeline.run_query()` and the CLI
`run` command. The facade calls the existing Step 5 orchestrator exactly once,
forwards the resulting `ConfidenceDecision` to the frozen Step 6 planner, admits
only `validated_plan_from_outcome()` to the Step 7 executor and returns the
existing `AssistantResponse` envelope with plan provenance, validation and
preflight reports. No HTTP endpoint or web framework is added.

**Reason.** Earlier decisions forbade a placeholder pipeline while the execution
boundary did not exist. Step 7 is now approved, so a thin, tested library facade
can join the real stages without reinterpreting the query or weakening the
validated hand-off.

**Consequence.** The "no `pipeline.py`" rule is superseded for Step 8 only by a
structural guard that requires a real module using the four real stage entry
points. Offline and end-to-end tests exercise the whole facade with sockets
blocked, and a 5,000-row performance test guards against gross end-to-end
regressions. Step 9 remains a Streamlit consumer of this library API.

---

## D-056 - Step 8.1 hardens result delivery, not stage boundaries

**Decision.** After Step 8 approval, correctness fixes are confined to the
existing facade and its already-owned execution/formula/NLU helpers.
Table-producing plans return and write actual sorted/filtered rows; schema
queries expose real workbook column metadata; plan ids are recomputed and
verified on validation and deserialization; Excel error cells are non-matches in
both formula masks and independent evaluation; query length and parse depth are
bounded; validation error envelopes are JSON-safe; and a failed atomic
replacement sweeps the backup created for that attempt. Planner-emitted Phase 1
node kinds must be accepted by evaluation and by the formula/table path, with a
structural architecture test enforcing the shared vocabulary.

**Reason.** The independent audit found no defect that invalidated the approved
repository baseline, but it did find supported queries that reported success
without delivering the correct result, plus late failures and non-serializable
error envelopes. Fixing those defects must not add a second interpretation path,
change the frozen planner contract or begin Step 9.

**Consequence.** At that checkpoint, the previously approved 755-test baseline
was preserved and extended to 773 tests. Step 0–7 behavior, offline defaults and
ValidatedPlan-only execution stay intact. Historical audit caveats remain as
records but are explicitly marked as superseded by the Step 8.1 hardening report.

---

## D-057 - Step 6.1 rejects aggregate-plus-sort plans at planning time

**Decision.** The inherited MEDIUM defect in which `sum salary sorted by region`
planned `Scan -> Aggregate -> Sort -> Emit(VALUE from sort)` is fixed at its
source. For `Intent.AGGREGATE`, the planner rejects a plan only when resolving
sort evidence would actually append a `SortNode`. The validator also enforces a
narrow source-kind matrix that mirrors the evaluator: `EmitKind.VALUE` and
`EmitKind.FORMULA` require a scalar-producing aggregate, while
`EmitKind.TABLE` accepts scan, filter, aggregate or sort sources. Deserialization
continues to route through the same validator.

**Reason.** A sort produces a frame, not a scalar. Admitting a scalar emit from a
sort deferred a knowable plan-shape error to execution, where it surfaced as
`execution_failed` instead of a typed planning rejection. Rejecting it in
planning is the smallest correct fix and avoids duplicating plan-shape knowledge
in the Step 8 facade or compensating in the evaluator.

**Consequence.** Aggregate output sorting is explicitly unsupported and fails
closed with `planning_rejected` / `invalid-plan`; plain aggregates, table sorts,
filter-plus-sort queries, schema queries and formula writes are unchanged.
Direction-only and unresolved sort evidence keep their previous rejection
reasons. The change is limited to Step 6 production modules and Step 6/8 tests;
Step 7 production logic and Steps 0–5 remain untouched. The baseline is extended
from 773 to 792 passing tests. The Step 8.1 audit record remains historical
evidence and the separate remediation record is
`docs/STEP6_1_PLAN_SHAPE_HARDENING.md`.

---

## D-058 - Step 9 is a thin Streamlit consumer of the one pipeline facade

**Decision.** The frontend is split into `frontend/app.py` (Streamlit widgets,
session state and rendering) and `frontend/service.py` (pure helpers). The helper
module contains the single call to `excel_assistant.pipeline.run_query()` and
imports no Streamlit; the app's only backend imports are the config loader, the
shared response and workbook schemas, and the helper module. The UI uploads
`.xlsx`/`.xlsm` bytes into a per-session temporary workspace, invokes the
existing facade once per submission, renders the shared `AssistantResponse`
envelope, and offers the generated workbook as a download. It offers
`copy_only` and `in_place_with_backup`; unconditional `in_place` stays
CLI/API-only.

**Reason.** Step 9 was defined as a Streamlit consumer of the library API, not a
second client with its own interpretation or execution logic. Keeping the
pipeline call in a Streamlit-free helper makes the boundary testable and prevents
the UI from growing parallel NLU, planning, validation or workbook-writing code.
Copying uploads into a temporary workspace preserves the guarantee that the
user's local original is never modified, even under the backup policy.

**Consequence.** No backend production module changed in Step 9 itself.
Architecture tests reject
imports of the NLU, planning, validation, execution or workbook internals and
direct `openpyxl`/`pandas` use in the frontend, and assert a single `run_query`
reference in the helper layer. Clarification quick replies are informational
labels rather than clickable actions: their values are dialogue control tokens
and the one-shot facade has no resume argument, so the UI requires a rephrased
free-text query. Temporary workspaces are not automatically removed because
Streamlit has no reliable session-shutdown hook. The baseline is extended from
792 to 838 passing tests; the implementation record is
`docs/STEP9_STREAMLIT_FRONTEND.md`. That statement is historical for the Step 9
change itself; the later query-binding remediation is recorded in D-059.

---

## D-059 - Anchored value evidence binds deterministically in planning

**Decision.** When Step 3 emits value-only evidence alongside an explicit
aggregate or sort field and no explicit condition, it labels that evidence for
workbook-aware binding rather than as an unresolved filter field. The planner
first resolves the explicit field, then binds each surviving literal by exact
case-insensitive match against sampled values of columns in that field's
worksheet. One match becomes an equality predicate; several literals for the
same column become membership. Zero matches, multiple candidate columns and a
missing worksheet are typed planning rejections. No candidate is chosen by sheet
order, semantic score or invented header name. The planner still never reads the
raw query, and only a rules-origin `PROCEED` can reach this path.

**Reason.** Live multi-sheet requests such as "average salary ... in the IT
department", "employees in Bangalore sorted by salary" and "total revenue for
Bangalore in January" name an aggregate or sort column but leave the filter
column implicit. NLU cannot see the workbook, so inventing a field there would
guess; the workbook-aware planner is the intended consumer of this evidence. A
sort/aggregate field fixes the worksheet, and sampled values make the binding
deterministic and auditable.

**Consequence.** D-030 and D-044 remain absolute for genuinely unanchored value
evidence: `unresolved-filter-field` and `missing-value-filter` still force
clarification, and semantic fallback never downgrades them. Explicit predicates
are never rebound; an explicit ambiguous field is still rejected. The frontend
is unchanged and still makes one `run_query()` call per submission. Written-out
cardinals in explicit top/superlative phrases become bounded row limits while a
bare superlative remains one row. At that checkpoint, this remediation extended
the suite from 838 to 876 passed tests and was additive to the Step 9 baseline.
Three real Streamlit/Playwright checks are opt-in and skipped by default because
they need a browser binary and a caller-supplied workbook; they cover upload,
visible values/rows, downloaded contents, console/page errors, source workbook
hash, cleared uploads and cancellation.

---

## D-060 - Exact cross-sheet lookups use explicit sheet roles

**Decision.** Phase 2 lookups distinguish the scan/context worksheet from the
lookup source worksheet. NLU may emit both only when their roles are explicit or
when one unlabelled worksheet completes exactly one explicit role; otherwise it
withholds the evidence. The planner binds both role entities to canonical
workbook sheet names and resolves the lookup key and return fields against the
lookup source only. Validation permits cross-sheet field references exclusively
inside that lookup node and still requires both fields to live on one physical
worksheet. The evaluator loads that secondary worksheet's cached values, and
formula generation qualifies each range from the field's owning sheet. VLOOKUP
additionally requires the two fields to share one contiguous data range on that
sheet.

**Reason.** The roadmap promises cross-sheet lookups, but a worksheet name alone
does not say whether it is the output context or the lookup table. Choosing by
word order or sheet order would guess. Keeping both roles unresolved until the
workbook-aware planner makes the choice preserves the NLU purity boundary and
the rule-origin execution gate. A single physical lookup sheet preserves exact
row alignment for scalar lookups and keeps duplicate/no-match semantics
identical to the single-sheet case.

**Consequence.** Existing single-sheet plan IDs, formulas and values are
unchanged. Exact-only and scalar-only remain enforced; approximate lookup,
table-returning lookup and split key/return sheets are still rejected. Ordinary
cross-sheet filter/sort/aggregate fields remain rejected. All execution still
requires a `ValidatedPlan`. Lookup joins are defined separately in D-061 and
remain blocked at Phase 1.

## D-061 - Exact joins are evaluator-only tables with a fixed contract

**Status.** Accepted for Checkpoint B (Phase 2).

**Context.** The roadmap lists joins beside lookups, but joins cannot be
reduced to a scalar formula or a lookup substitution. They need a cardinality
rule, explicit output fields and a response shape that does not pretend a
single Excel cell can hold the result.

**Decision.** `Intent.JOIN` is a deterministic, rules-only Phase 2 intent. It
carries unresolved `JoinSpec` evidence; semantic predictions can neither author
join parameters nor enable the phase. The planner emits exactly
`Scan -> Join -> Emit(TABLE)`. `INNER` and `LEFT` are the only supported types.
Right-side keys must be unique; left-side keys may repeat. All matching is
exact and scalar-keyed, with no coercion, wildcard, approximate or error-key
matching. Numeric key identity uses exact decimal values, so large integers are
not collapsed by float conversion. Approximate/fuzzy join wording, repeated join
or projection clauses and aliases containing projection cues are withheld as
ambiguous or unsupported evidence. Every projection has an explicit alias,
aliases are unique case-insensitively, and unqualified fields that resolve to
both sides are rejected. The evaluator materialises a table; the formula
generator returns no formula for join plans and the table writer materialises
the result.

**Reason.** A canonical shape and explicit aliases keep the AST auditable and
prevent silent downgrades to lookups or guessed columns. Requiring unique right
keys makes each left row produce at most one output row, preserving a stable
left-ordered table without inventing a many-to-many contract. Evaluator-only
execution preserves Excel formula fidelity guarantees because no unsupported
spill or array formula is generated.

**Consequence.** Joins stay phase-gated at Phase 1, require a rules-origin
`PROCEED` decision and a validator-issued `ValidatedPlan`, and are excluded from
the frozen semantic training corpus until separately retrained. Blanks, errors
and unknown values never match; unmatched `LEFT` rows retain left projections
and null right projections. Approximate joins, outer join variants other than
`LEFT`, `SELECT *` and table-returning lookups remain rejected. Charts and
pivots were outside the Phase 2 contract; later phases admit charts at phase 3
and static pivots at phase 4 through their own validated contracts.

---

## D-062 - Phase 3A charts are deterministic static artifacts

**Status.** Accepted; original Phase 3A scope is superseded by Phase 3B for
chart-type support. The deterministic static-artifact decision remains in force.
The decision text below records the original 3A decision; the addendum at the
end records the current Phase 3B chart scope.

**Context.** Chart requests have been recognised but rejected since Phase 1.
openpyxl can create static chart objects, but those objects do not recalculate
and cannot preserve every advanced Excel chart feature. Letting a chart plan
enter formula generation would invent a scalar formula for a tabular artifact
and weaken the fidelity guarantees.

**Decision.** `CREATE_CHART` is admitted only at configured phase 3 or later.
Rules evidence carries `ChartSpec` (type, category, values, optional title) on
`NLUResult.chart`. In the original 3A slice the planner emitted exactly
`Scan -> Chart` and validation admitted only `BAR`, `COLUMN` and `LINE`, one
category field and one or more distinct numeric value fields on the scan
worksheet. The evaluator reads cached values
in row order, represents blanks as `None`, and rejects Excel errors rather than
coercing them. The safe writer alone creates a deterministic helper worksheet
and one chart object at a configured anchor. Chart plans bypass formula
generation, linting and recalculation validation. `ExecutionResult.chart`
reports placement metadata matching the written workbook.

**Reason.** Deterministic cached-value evaluation keeps offline behavior
reproducible and preserves the no-invention rule. Keeping all workbook mutation
inside the writer maintains the single mutation boundary. Limiting the first
chart phase to three static types avoided half-supported combo, secondary-axis
and chart-sheet contracts.

**Consequence.** Phase 1/2 plans, protected hashes and plan-ID derivation are
unchanged; at the Phase 3 checkpoint pivots and native PivotTables remained
blocked. Phase 4 later admitted static summary-table pivots while native
PivotTables stayed out of scope. Charts are frozen at execution time and do not
follow later source edits. Combo charts, advanced themes and chart sheets remain
rejected. Phase 3A is a separate commit from the pushed Phase 1/2 baseline.

**Phase 3B addendum.** `PIE`, `DOUGHNUT` and `AREA` are now supported under the
same frozen cached-value, writer-only model: `PIE` and `DOUGHNUT` require one
value field; `AREA` accepts multiple value fields. `SCATTER` and bubble requests
remain unsupported and receive a clear clarification instead of a silent
substitution. Helper-sheet replacement requires provenance, marker and header
agreement so a genuine user worksheet is never deleted.

---

## D-063 - Phase 5A reconciles documentation and typing without behavior change

**Status.** Accepted; the Phase 5A changes remain uncommitted at the end of this
checkpoint.

**Context.** Phase 3B shipped the final static-chart set and Phase 4 shipped
static pivot summaries plus a versioned `PivotRecipe`, but current-state
documentation still contained pre-implementation capability claims. One private
pipeline annotation also named `WorkbookSchema` without importing it, which is
runtime-safe under postponed annotations but unresolved by `get_type_hints()`.

**Decision.** Correct current-state documentation to match shipped code and
tests, mark historical checkpoint claims explicitly historical, add
`docs/PHASE4_STATIC_PIVOTS.md`, and import `WorkbookSchema` in `pipeline.py` so
`_schema_query_data()` resolves under annotation introspection and static
checks. Planner, validator, executor, write-policy, response-contract and
protected-file behavior are unchanged.

**Reason.** A verified documentation and typing baseline prevents later safety
remediation from inheriting contradictory capability claims or an unresolved
contract annotation.

**Consequence.** `run_query()` keeps its public signature and behavior, and
acceptance requires the existing full suite to remain green with no reduction
in test count. Phase 5B and 5C remediation is not started by this decision.

---

## D-064 - Phase 5C adds a narrow clarification/resume lifecycle

**Status.** Accepted for implementation; Phase 5C is implemented checkpoint by
checkpoint and remains uncommitted until separately approved.

**Context.** D-010 requires a clarification payload that can resume the exact
request. D-058 records the historical Step 9 one-shot UI, D-063 freezes the
Phase 5A public signature, and `CHECKPOINT_F` forbids converting an old
clarification into a plan without rules-backed evidence. The final Phase 5C
audit defines a narrow way to satisfy all three safety goals: resume is an
opt-in facade argument, stored rules evidence is strictly versioned and
fingerprinted, and every executable resume re-enters the existing planner,
validator, workbook, source, collision and writer gates.

**Decision.** Add an optional keyword-only `clarification_answer` argument to
`run_query()` and `frontend.service.run_assistant()`. Library callers may omit
`session_id`, in which case a fresh session id is generated; CLI callers keep
passing the literal `"session"`. The frontend may turn quick replies into
actions, but quick-reply control tokens are never submitted as natural-language
queries. A pending clarification stores a complete, immutable, JSON-safe
`ConfidenceDecision` evidence snapshot plus structured provenance; it stores no
workbook path, workbook bytes, workbook hash, schema, plan, output path or
execution token. Resume uses a one-time token, opaque upload binding id, session
id, pending id, epoch and fingerprint. Only the exact P1 operation-negation
warning and the narrowly defined P2 rules-threshold confirmation may produce a
private confirmation grant. All semantic-origin, conflict, missing-parameter,
phase-gated, unsupported, blocked or ambiguous decisions remain non-executable.
`ValidatedPlan` remains the sole execution authority.

Session commit reservation, actual filesystem output commitment and final
response/session publication are separate linearization points. Reservation
prevents supersession; it is not output authority. Writer writes use a narrow
`CommitAuthorizer` checkpoint protocol without exposing the store or holding a
store lock across filesystem I/O. Race semantics are: a fresh request before
reservation wins; a fresh request after reservation is rejected with
`commit_in_progress`; an irreversible in-flight replacement is not revoked; and
publication failure after replacement reports accurate committed output state
without retrying an uncertain write. Process-local in-memory coordination is
the supported deployment model; restart persistence and multi-process
coordination remain out of scope.

Additive `data.context.resume` and `data.commit` metadata may be emitted. No new
top-level response field, response status or error code is introduced. Tokens
are redacted from UI diagnostics, logs, query text and exception details.

**Supersession.** This decision supersedes only:

1. D-058's statement that quick replies are informational and that the one-shot
   facade has no resume argument.
2. D-063's statement that `run_query()` keeps its public signature unchanged.
3. `CHECKPOINT_F.md:294-296`'s stored-evidence confirmation restriction, only
   for the exact P1/P2 cases authorized by this decision and only under a
   private, fingerprint-bound grant.

All other clauses of D-010, D-047, D-052, D-058, D-063 and `CHECKPOINT_F`
remain in force. In particular, rules-first interpretation, semantic advice as
advisory-only, `ValidatedPlan` as the only execution authority, all validation,
archive, stale-workbook, collision and write-policy safeguards, offline
operation and the no-reduction test-count rule are retained.

**Reason.** The historical one-shot facade prevented stale quick-reply tokens
from becoming bogus queries, but it also prevented D-010's pending state from
being used. The Phase 5C audit closed the safety gaps with structured
provenance, strict snapshots, one-time tokens, bounded session state and
explicit commit linearization, allowing resume without creating a second
interpretation path or a second execution authority.

**Consequence.** Existing fresh-call behavior is unchanged. Resume is opt-in,
rules-first, narrow and fail-closed. Initial CLARIFY still performs no workbook
access. Every executable resume re-enters current configuration, schema, plan,
validation, source, archive, stale-workbook, collision and writer checks.
Historical statements in earlier records remain historical and are not
silently rewritten.
