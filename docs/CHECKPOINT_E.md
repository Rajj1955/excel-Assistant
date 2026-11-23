# Checkpoint E — Confidence Orchestration

**Status: APPROVED AND LOCKED.** Steps 0–5 are complete; Step 6 is approved to begin.

Step 5 adds a deterministic, rules-first confidence layer around the unchanged
Step 3 interpretation. The semantic model trained and evaluated in Step 4 is
**advisory only**: it is consulted when rules leave a query unresolved, it never
overrides rules evidence, it never supplies a missing column, filter value,
operator or aggregate, and it never directly authorises execution.

Step 0–4 architecture was not redesigned. `interpret_query`, the Step 1–4
contracts, the training dataset, the classifier implementations and the Step 4
evaluation path are unchanged.

---

## 1. Why raw Logistic Regression probability is not a confidence score

A logistic-regression `predict_proba` maximum is a model score, not a promise
about correctness. Measured on the committed datasets (seed 42):

| Model | Hold-out accuracy | Hold-out ECE (raw) | Probe accuracy | Probe ECE (raw) |
|---|---|---|---|---|
| TF-IDF + LR | 91.1% | 0.226 | 69.4% | 0.194 |
| Embedding + LR | 95.6% | 0.218 | 79.2% | 0.164 |

ECE is the sample-weighted absolute gap between accuracy and mean confidence
over ten equal-width bins. A well-calibrated score would have ECE near zero.
These values show systematic miscalibration, and calibration is worse on the
disjoint handcrafted probe set than on template held-out data.

**Chosen approach: single-parameter temperature scaling** fitted on the
stratified held-out split by grid-search minimisation of multiclass negative
log-likelihood (86-point log-spaced grid, 0.20–5.01). It preserves score ranking,
needs no labels at query time, and cannot overfit dozens of parameters on 90
examples. Fixed-bin empirical calibration was considered but requires reliable
per-bin counts; with 72 probe examples spread over ten bins the estimates are
too unstable to use as a runtime mapping. Temperature is the only value applied
at query time; reliability diagrams are recorded as evidence, not used for a
second runtime correction.

Calibration results from `calibrate-confidence`:

| Model | Temperature | Hold-out ECE raw → cal. | Hold-out Brier raw → cal. | Probe ECE raw → cal. | Probe Brier raw → cal. | High band probe accuracy / coverage |
|---|---|---|---|---|---|---|
| TF-IDF + LR | 0.437 | 0.226 → 0.046 | 0.176 → 0.101 | 0.194 → 0.112 | 0.426 → 0.371 | 100.0% / 47.2% |
| Embedding + LR | 0.317 | 0.218 → 0.026 | 0.135 → 0.062 | 0.164 → 0.127 | 0.319 → 0.324 | 90.4% / 72.2% |

Interpretation:

* Temperature scaling substantially improves *held-out* calibration, but probe
  ECE remains roughly three to five times larger. The policy is therefore
  driven by probe evidence, not the flattering held-out numbers.
* Calibration does not change ranking or accuracy; it only changes the meaning
  of the number used for thresholds.
* The embedding high band is **not** 100% accurate on the probe set
  (90.4%, 52/72 examples at or above 0.90). This is the direct reason a high
  score cannot be treated as an execution licence.
* Out-of-distribution text still receives near-1.0 calibrated `unknown`
  probabilities (for example, `xyzzy nonsense foo` → 1.000 `unknown`). That is
  safely rejected, but it is a known limitation of the current softmax model.

The bundle at `backend/models/intent_calibration.json` records both profiles
with model, dataset, configuration and model-byte hashes, seed, fitted time, and
full reliability bins. It is generated locally and git-ignored. The loader
verifies both config drift and the calibrated model artefact hash before use.

---

## 2. Confidence policy thresholds and rationale

All thresholds live in `OrchestrationConfig` and are environment-overridable.

| Threshold | Default | Rationale |
|---|---|---|
| `high_threshold` | `0.90` | TF-IDF high band is 100% accurate on the probe, embedding is 90.4%. It is the strongest available band, not a guarantee. |
| `medium_threshold` | `0.70` | Probe reliability diagrams show a sharp accuracy rise from roughly 0.55–0.60 upwards; 0.70 is the first conservative confirmation band. |
| `reject_threshold` | `0.40` | Below the probe's 0.4–0.5 region, top-label accuracy is near chance for several bins. Such predictions are not actionable. |
| `min_top_two_gap` | `0.30` | Prevents a barely-leading distribution from entering the high band merely because both top scores are large. A 0.95/0.94 split is downgraded to medium. |
| `intent_threshold` (Step 4) | `0.80` | Unchanged acceptance bar for a clean deterministic rule. Rules at or above it proceed without loading a model. |
| `rule_short_circuit` (Step 4) | `0.95` | Unchanged marker for the strongest rule band; it never blocks a rule that already cleared 0.80. |

Band ordering `reject < medium < high` is enforced by a Pydantic validator.

### Handling by prediction type

| Prediction kind | Band | Decision | Wire response |
|---|---|---|---|
| Clean rule at ≥ 0.95 | `HIGH` | `PROCEED` (source `rules`) | `ok` |
| Clean rule at 0.80–0.95 | `MEDIUM` | `PROCEED` (source `rules`) | `ok` |
| Rule below 0.80 | `LOW` | `CLARIFY` | `clarification_required` |
| Phase-gated rule intent | `UNSUPPORTED` | `REJECT` | `unsupported` |
| `unsupported-aggregate` / ambiguous / negated / unresolved filter | per gate | `REJECT` or `CLARIFY` | `unsupported` or `clarification_required` |
| Model calibrated ≥ 0.90 and gap ≥ 0.30 | `HIGH` | `CLARIFY` — `CONFIRM_INTERPRETATION` or `MISSING_PARAMETER` | `clarification_required` |
| Model calibrated ≥ 0.70 (or high score with small gap) | `MEDIUM` | `CLARIFY` — `CONFIRM_INTERPRETATION` | `clarification_required` |
| Model calibrated 0.40–0.70 | `LOW` | `CLARIFY` — `REPHRASE` | `clarification_required` |
| Model calibrated < 0.40 | `LOW` | `REJECT` | `error`, `code=low_confidence` |
| Rules and model disagree | `CONFLICT` | `CLARIFY`, rules intent preserved | `clarification_required` |
| Model intent `UNKNOWN` or future phase | `UNSUPPORTED` | `REJECT` | `unsupported` |
| Model missing, unreadable or drifted | `LOW` | `CLARIFY`, rules-only fallback | `clarification_required` |

**No semantic-origin path produces `PROCEED`.** This directly implements the
requirement that high confidence on familiar templates must not automatically
mean a query is safe to execute.

---

## 3. Decision flow

```
interpret_query(query)                  (unchanged NLUResult)
  |
  +-- phase gate / Step 3 hard warnings? --> REJECT / CLARIFY (model not loaded)
  |
  +-- rules resolved and confidence >= 0.80? --> PROCEED (model not loaded)
  |
  +-- semantic disabled / unavailable? --> CLARIFY (rules-only, nothing invented)
  |
  +-- calibrated advisory prediction
        +-- future phase or UNKNOWN? --------------> REJECT
        +-- disagrees with rules intent? ---------> CONFLICT -> CLARIFY
        +-- high band ----------------------------> CLARIFY (confirm / missing params)
        +-- medium band --------------------------> CLARIFY (confirm)
        +-- low band < reject threshold ----------> REJECT
        +-- low band otherwise -------------------> CLARIFY (rephrase)
```

### Observed decision-flow examples

Produced by `python -m excel_assistant.cli orchestrate <query>` with the
generated local calibration bundle and embedding model.

**1. Deterministic rule, high band — executed path, model never loaded**

```
query:    what columns are in the workbook
decision: proceed   band: high   source: rules   intent: schema_query
reason:   rules-resolved: 'schema_query' matched with confidence 0.97 >= 0.80;
          semantic fallback was not consulted
response: status=ok
```

**2. Deterministic rule, medium band — still proceeds without the model**

```
query:    show rows where region is West
decision: proceed   band: medium   source: rules   intent: filter_rows
reason:   rules-resolved: 'filter_rows' matched with confidence 0.90 >= 0.80
response: status=ok
```

**3. Unsupported aggregate — absolute veto**

```
query:    median salary by department
decision: reject   band: unsupported   source: rules
reason:   unsupported-aggregate: no approved Phase 1 aggregate was requested;
          a different aggregate was not substituted
preserved: unsupported-aggregate: 'median' is not an approved Phase 1 aggregate
response: status=unsupported, operation=unsupported-aggregate, required_phase=1
```

**4. Negated operation — clarification, evidence preserved**

```
query:    do not sum salary
decision: clarify   band: medium   source: rules   intent: aggregate
reason:   operation-negated: the requested operation is negated and must not be
          executed without explicit confirmation
response: status=clarification_required, kind=confirm_interpretation,
          warnings include the original operation-negated warning
```

**5. Future-phase intent — model cannot unlock it**

```
query:    draw a chart of revenue
decision: reject   band: unsupported   source: rules   intent: create_chart
reason:   phase-gated: 'create_chart' requires phase 3; current phase is 1
response: status=unsupported, required_phase=3
```

**6. High-confidence-but-incorrect model — conflict, rules preserved**

```
query:    show me the sales figures
rules:    filter_rows (0.80)
model:    aggregate, calibrated_confidence=0.957
decision: clarify   band: conflict   source: rules   intent: filter_rows
reason:   model-conflict: rules='filter_rows', model='aggregate'; rules were preserved
response: status=clarification_required, context.conflicts includes the evidence
```

A 0.957 calibrated score did not override a deterministic rule and nothing was
executed.

**7. High-confidence model, no rules intent — still clarification**

```
query:    please summarise the figures
decision: clarify   band: high   source: semantic   intent: aggregate
reasons:  calibrated-high: score 0.98, gap 0.98
          missing-parameters: no column, value, operator or aggregate was invented
          advisory-only: high confidence on a familiar template does not by itself
          authorize execution; confirmation is required
response: status=clarification_required, kind=missing_parameter
```

**8. Low-confidence model — rephrase**

```
query:    display the results
decision: clarify   band: low   source: semantic
reason:   calibrated-low: score 0.70; rephrase required before any downstream action
response: status=clarification_required, kind=rephrase
```

A calibrated score below `reject_threshold` is rejected outright with
`error.code=low_confidence` (covered by
`test_low_confidence_below_reject_threshold_is_rejected`).

**9. Model `UNKNOWN` — rejected, not guessed**

```
query:    xyzzy nonsense foo
model:    unknown, calibrated_confidence=1.000
decision: reject   band: unsupported   source: semantic
reason:   model-unknown: the advisory model produced no usable intent
```

---

## 4. Files added or changed

### Added

* `backend/excel_assistant/schemas/confidence.py` — `ConfidenceBand`,
  `ConfidenceSource`, `CalibrationMethod`, `ReliabilityBin`,
  `ReliabilityMetrics`, `ModelPrediction`, `CalibrationProfile`,
  `CalibrationBundle`, `ConfidenceDecision`.
* `backend/excel_assistant/confidence/{__init__,calibration,artifacts,loader,orchestrator,responses}.py`
  — calibration maths, local artefact handling, lazy model loading, fixed
  decision order, and response mapping.
* `backend/tests/unit/test_confidence_{schemas,orchestrator,calibration,artifacts,responses}.py`
  and `test_cli_confidence.py`.
* `backend/tests/integration/test_confidence_flow.py`.
* `backend/tests/architecture/test_confidence_offline.py`.

### Changed

* `backend/excel_assistant/config.py` — added `OrchestrationConfig`,
  `AppConfig.orchestration`, boolean/choice environment helpers and seven new
  environment variables. Existing Step 0–4 configuration is unchanged.
* `backend/excel_assistant/cli.py` — added `calibrate-confidence` and
  `orchestrate` commands.
* `backend/tests/conftest.py` — added lightweight fixtures for controlled
  predictions, interpretations and predictor doubles.
* `README.md`, `docs/ARCHITECTURE.md`, `docs/DECISIONS.md` — Step 5 evidence,
  decisions D-039–D-045 and the updated checkpoint table.

`nlu/rules.py`, `nlu/interpret_query`, `training/*`, the committed datasets and
all Step 1–4 schemas are untouched.

---

## 5. Test results

New Step 5 tests: **89 passed** (7.8 s for the integration subset including one
real model load).

| File | Tests |
|---|---|
| `tests/unit/test_confidence_schemas.py` | 8 |
| `tests/unit/test_confidence_orchestrator.py` | 28 |
| `tests/unit/test_confidence_calibration.py` | 15 |
| `tests/unit/test_confidence_artifacts.py` | 12 |
| `tests/unit/test_confidence_responses.py` | 6 |
| `tests/unit/test_cli_confidence.py` | 4 |
| `tests/integration/test_confidence_flow.py` | 9 |
| `tests/integration/test_confidence_reproducibility.py` | 1 |
| `tests/architecture/test_confidence_offline.py` | 6 |

Coverage of the requested cases:

| Requirement | Test(s) |
|---|---|
| Rules priority | `test_resolved_rules_short_circuit_without_consulting_model`, `test_rules_take_priority_over_high_confidence_semantic_disagreement`, `test_only_rules_can_produce_proceed` |
| High-confidence but incorrect | `test_rules_take_priority_over_high_confidence_semantic_disagreement` (0.99 wrong model vs rules), `test_semantic_prediction_can_never_set_decision_to_proceed` |
| Low confidence and threshold boundaries | `test_calibrated_band_thresholds`, `test_calibrated_thresholds_are_inclusive_boundaries` (exactly 0.40 / 0.70 / 0.90 and gap 0.30), `test_low_confidence_below_reject_threshold_is_rejected`, `test_medium_confidence_requests_confirmation` |
| Conflicting rule/model results | `test_rules_take_priority_over_high_confidence_semantic_disagreement`, and the real-model conflict flow in example 6 above |
| Ambiguous / unresolved filter fields | `test_ambiguous_filter_field_is_preserved_and_blocks_execution`, architecture contract test |
| Unsupported queries | `test_unsupported_aggregate_is_rejected_without_model`, `test_model_unknown_intent_is_rejected`, integration unsupported cases |
| Missing / unavailable model | `test_missing_model_degrades_to_rules_clarification`, `test_corrupt_model_artifact_degrades_without_raising`, `test_semantic_disabled_skips_model_entirely`, `test_semantic_fallback_reports_unavailable_without_artifacts`; all degrade to `CLARIFY`/rules, never semantic `PROCEED` |
| Deterministic output and artefact reproducibility | `test_repeated_orchestration_is_deterministic`, `test_confidence_orchestration_is_deterministic_across_processes`, `test_calibration_bundle_is_reproducible_and_hash_verified`, `test_temperature_fit_uses_only_the_deterministic_holdout_split` |
| No future-phase execution | `test_future_phase_rules_intent_is_rejected`, `test_future_phase_model_prediction_cannot_unlock_phase`, integration phase tests |
| No invented parameters | `test_high_confidence_semantic_without_parameters_invents_nothing`, conflict and missing-parameter tests |
| Step 3 evidence preserved | `test_ambiguous_filter_field_is_preserved_and_blocks_execution`, `test_negated_operation_requires_confirmation_and_skips_model`, `test_response_preserves_step3_warnings_end_to_end` |
| Offline / no LLM | `test_confidence_import_is_offline_and_lightweight`, `test_confidence_modules_do_not_import_llm_clients` |
| No hidden execution | `test_confidence_layer_has_no_hidden_workbook_execution` (no execution package or workbook writer import) |

Full suite (from `backend`, `PYTHONIOENCODING=utf-8`):

```
$ ..\.venv\Scripts\python.exe -m pytest -q -o addopts=""
462 passed in 19.37s
```

Before Step 5 the suite was 373 passed. No pre-existing test was removed or
weakened.

---

## 6. Limitations and residual risk

1. **Probe set is small (72 examples).** High-band accuracy estimates have wide
   confidence intervals (52/72 for the embedding model). The high band is
   deliberately not an execution authority.
2. **Temperature scaling does not fix semantic errors.** It only recalibrates
   score magnitude. A wrong intent can still receive a high score; conflict
   detection and confirmation are the mitigation, not the score alone.
3. **Over-confidence on `UNKNOWN`.** Out-of-distribution text often receives a
   near-1.0 calibrated `unknown` probability. It is rejected, but it inflates
   mean confidence and would benefit from a future out-of-distribution detector
   or a dedicated abstention head.
4. **No workbook-aware resolution yet.** Step 5 does not resolve columns or
   filter values; it only preserves Step 3 evidence. Workbook-aware resolution
   remains a later step and is the intended consumer of the unresolved-filter
   warnings.
5. **No clarification resume flow yet.** `ClarificationRequest` and
   `PendingClarification` contracts exist, but session persistence and answer
   merging are later work. Step 5 returns a clarification and stops.
6. **Calibration artefact is generated, not committed.** A fresh checkout must
   run `train-intent` for both models and then `calibrate-confidence`. Missing
   artefacts degrade safely to rules-only clarification.
7. **Semantic model loads on first unresolved query.** Loading is lazy and
   local-only, but the first fallback query pays the embedding model load cost.

---

## 7. Final lock checks confirmed

| Check | Confirmation | Evidence |
|---|---|---|
| Calibration split integrity | Temperature scaling was fitted **only** on the deterministic stratified held-out split. The disjoint 72-example probe set was never passed to the temperature fit; it is used only to measure reliability and high-band policy quality. | `build_calibration_profile()` calls `fit_temperature()` with `raw_holdout`/`holdout_truths`; `test_temperature_fit_uses_only_the_deterministic_holdout_split` spies on the fit inputs and asserts exactly the hold-out truths. |
| Artefact reproducibility | `calibrate-confidence` regenerates the bundle locally from the committed datasets and trained artefacts. Dataset, config, model-file bytes and model-kind are recorded and verified on load. | `test_calibration_bundle_is_reproducible_and_hash_verified`, `test_verify_profile_detects_config_drift`, `test_verify_profile_detects_dataset_drift`, `test_verify_profile_detects_model_artefact_drift`; CLI output shown above. |
| Threshold boundaries | Inclusive boundaries are explicit: score `0.40` remains `LOW`/`CLARIFY` (rejection is `< 0.40`), `0.70` is `MEDIUM`, `0.90` with top-two gap exactly `0.30` is `HIGH`. | `test_calibrated_thresholds_are_inclusive_boundaries`. |
| Rules-only fallback | Missing, invalid, disabled or drifted calibration/model artefacts degrade to a rules-only `CLARIFY`. No semantic-origin decision can set `PROCEED`; every `PROCEED` has `source=rules` and `model_prediction=None`. | `test_missing_model_degrades_to_rules_clarification`, `test_corrupt_model_artifact_degrades_without_raising`, `test_semantic_disabled_skips_model_entirely`, `test_only_rules_can_produce_proceed`. |
| No hidden execution | The orchestration layer only returns `ConfidenceDecision` and `AssistantResponse`. It does not import the execution package or a workbook writer, and it performs no file writes. | `test_confidence_layer_has_no_hidden_workbook_execution`; architecture guard blocks `excel_assistant.execution`, `openpyxl` and `xlsxwriter` imports from the confidence path. |

---

## 8. Checkpoint E gate

**Approved and locked.** Steps 0–5 are complete and must not be redesigned. The
accepted invariants are: deterministic rules have highest priority; semantic
predictions are advisory and cannot independently produce `PROCEED`; Step 3
ambiguity and unresolved-filter evidence remain authoritative; future-phase
intents remain blocked; missing/unavailable models degrade safely; operation is
offline-first; and confidence is not execution permission. Step 6 may now begin.
