# CP7B Audit Notes

**Verdict:** `PASS WITH NON-BLOCKING FINDINGS`  
**Scope:** F1 Streamlit cancel assertion, F2 exact server-side token invalidation, F4 accurate cancel wording, plus follow-up hardening.

## Progress

- F1, F2, and F4 are implemented in the working tree.
- Independent read-only audit completed; authority boundaries, token lifecycle, replay behavior, redaction, compatibility, and regression coverage were checked.
- Re-audit hardening added focused coverage: public `pipeline.cancel_clarification` invalidation, UI-path proof that the exact store entry is removed and no commit artifact appears, CLI no-commit proof, and broader frontend ResumeStore boundary guards.
- Follow-up hardening implemented:
  - NB1: success renderer now renders redacted details.
  - NB2: unconfirmed cancellation now uses a distinct warning.
  - NB4: non-ASCII cancellation bindings now fail safely.
  - NB3 remains an accepted residual risk.
- No CP8/deployment/release work performed.
- No `git add`, commit, push, reset, restore, checkout, stash, clean, revert, or history rewriting performed.
- Branch `master`, HEAD / master / origin/master remain `d19c96145ae510b3976199c482c2c827a228d573`; no `upstream` remote is configured in this clone.
- Protected hashes rechecked: `docs/DECISIONS.md` `118fa9a0…`, `backend/excel_assistant/schemas/plan.py` `6fa1bc7a…`, `backend/pyproject.toml` `0d1aba47…`, `docs/STEP8_1_HARDENING.md` `e64530eb…`; the latter three remain byte-identical to `HEAD`.
- `git diff --check`: exit `0`.
- Worktree: `27 tracked modified, 28 untracked, 0 staged`.

## Key findings

### Remediation status

| Finding | Status | Evidence |
|---|---|---|
| F1 | PASS | `frontend/app.py` uses `st.info`; `test_streamlit_app.py` asserts `app.info`, cleared state, one initial query, no follow-up resume, and token redaction. |
| F2 | PASS | `ResumeStore.cancel_pending()` removes the exact `(session_id, pending_id, binding_id)` entry under lock; replay raises `ResumeTokenError`; unrelated sessions/newer pendings survive; duplicate/stale/mismatch cancels are safe no-ops. No direct store method calls in `frontend/app.py` or `frontend/service.py`. |
| F4 | PASS | Streamlit and CLI now say the initial query ran but no follow-up resume or workbook commit was performed; no `"No query was executed"` string remains. |

### Follow-up hardening

| Finding | Status | Evidence |
|---|---|---|
| NB1 redacted success renderer | FIXED | `frontend/app.py` renders `st.json(safe_details(response.data))`; AppTest asserts token and reservation id are absent and `[redacted]` appears. Architecture guard rejects `st.json(response.data)`. |
| NB2 unconfirmed-cancellation wording | FIXED | Failure path uses `st.warning("Could not confirm cancellation...")`; AppTest asserts the warning and that no success info is shown. |
| NB3 public-field cancellation key | ACCEPTED | Cancellation uses session/pending/binding identity, not the bearer token. Worst case is same-process DoS by a party that already knows public fields; no privilege escalation or commit bypass. |
| NB4 non-ASCII binding handling | FIXED | Store returns `False` for non-ASCII binding input; adapter raises `ResumeTokenError`; pending entry remains intact. Tests cover both paths. |

### Authority and compatibility

- `ValidatedPlan` remains sole execution authority; D-064 contract unchanged.
- `pipeline.cancel_clarification()` is a thin public facade delegating only to `pipeline_resume.cancel_clarification()`; no private authority material in facade, UI, or CLI output.
- `run_query` signature and public response envelope unchanged; structured `commit_outcome` behavior untouched.
- `test_step9_frontend_boundaries.py` allows the new public `cancel_clarification` alias alongside `run_query`; it still permits exactly one pipeline import statement and still forbids a second execution path.

### Test evidence

| Suite | Result |
|---|---|
| CP7B targeted cancellation / architecture / CLI / frontend / pipeline | `74 passed` |
| Isolated Streamlit AppTest | `21 passed` |
| Isolated frontend/service/architecture | `128 passed` |
| Focused phase5c | `232 passed` |
| Full backend (isolated Streamlit venv) | `1652 passed, 3 skipped` |

The 3 skips are the opt-in live-browser smoke tests (`EXCEL_ASSISTANT_LIVE_BROWSER=1`); zero failures. Compared with the CP7A baseline of 1,619 passed / 5 skipped, the increase is CP7B cancellation coverage plus the 21 Streamlit AppTest cases that only collect when Streamlit is installed.

## Remaining next steps

1. Keep all changes unstaged, uncommitted, and unpushed.
2. Do not start CP8, deployment, or release work without explicit approval.
3. Re-run targeted, isolated Streamlit, affected, and full backend suites after any further edit.
4. Consider token-bound cancellation only if the process-local store is ever exposed to a multi-tenant threat model.
