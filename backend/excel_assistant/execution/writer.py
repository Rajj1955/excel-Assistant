"""Safe workbook writing for Step 7 executions.

This module is the only Step 7 component that mutates workbook files. It never
reads natural language and never accepts a raw plan. Writes are driven by
already generated :class:`FormulaSpec`, :class:`ChartData` or :class:`PivotData`
values and immutable audit records. Static chart data and static pivot summaries,
their helper worksheets and pivot recipe sidecars are materialised here and
nowhere else.

The default policy copies the source workbook to ``<name>_assistant.xlsx``.
An existing copy-only destination is backed up (or rejected when configured)
instead of being silently destroyed. In-place policies require an explicit
caller choice, create a timestamped backup when configured, and replace the
target with an atomic ``os.replace``. Every replacement rechecks the
destination hash immediately before committing.
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import tempfile
from contextlib import contextmanager
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from threading import Lock
from typing import Any, Iterator, Literal, cast
from zipfile import BadZipFile
from xml.etree.ElementTree import ParseError

from openpyxl import load_workbook
from openpyxl.chart import (
    AreaChart,
    BarChart,
    DoughnutChart,
    LineChart,
    PieChart,
    Reference,
)
from openpyxl.packaging.custom import StringProperty
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import column_index_from_string
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.workbook.properties import CalcProperties
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.formula import ArrayFormula

from excel_assistant.config import AppConfig, is_valid_pivot_recipe_suffix
from excel_assistant.enums import OutputCollisionPolicy, OutputMode, WritePolicy
from excel_assistant.errors import (
    ConfigurationError,
    ExcelAssistantError,
    ExecutionError,
    OutputCollisionError,
    PlanningError,
    StaleWorkbookError,
    WorkbookError,
    WorkbookLockedError,
    WorkbookStructureError,
)
from excel_assistant.planning.a1 import (
    EXCEL_MAX_COL,
    EXCEL_MAX_ROW,
    parse_a1_cell,
)
from excel_assistant.execution.evaluator import require_validated_plan, require_validation_issued_plan
from excel_assistant.schemas.execution import (
    AuditEntry,
    ChartData,
    FormulaSpec,
    IndependentValue,
    PivotArtifact,
    PivotData,
    PivotRecipe,
    TableResult,
)
from excel_assistant.schemas.plan import ChartType
from excel_assistant.schemas.resume import CommitAuthorizer
from excel_assistant.workbook.source import open_workbook_source

_CONTROL_CHARS = re.compile(r"[\x00-\x1f\x7f]")
_UNSAFE_TEXT_PREFIXES = ("=", "+", "-", "@")
_RESULTS_HEADERS = (
    "run_id",
    "timestamp",
    "query",
    "plan_id",
    "ast_hash",
    "source_path",
    "output_path",
    "write_policy",
    "formula",
    "independent_value",
    "warnings",
    "workbook_hash",
)
_OUTPUT_COLLISION_BACKUP_WARNING = "destination-collision-backup"
_OUTPUT_COLLISION_REPLACED_WARNING = "destination-replaced"

# One process-local critical section serialises every workbook replacement.
# Pivot writers additionally hold their per-output advisory file lock inside it.
_WRITER_LOCK = Lock()


@dataclass
class _CommitProgress:
    """Mutable, private write progress used only by the commit authorizer."""

    outcome: Literal[
        "committed",
        "committed_unverified",
        "rolled_back",
        "failed",
        "aborted",
    ] = "aborted"
    replacement_occurred: bool = False
    rollback_confirmed: bool = False


def _require_commit_authorizer(value: object) -> CommitAuthorizer | None:
    """Accept only checkpoint callbacks that also prove private context binding."""

    if value is None:
        return None
    if (
        not callable(getattr(value, "validate", None))
        or not callable(getattr(value, "release", None))
        or not callable(getattr(value, "_matches_context", None))
    ):
        raise ExecutionError(
            "commit authorizer does not implement the writer checkpoint protocol",
            details={"commit_reason": "invalid_authorizer"},
        )
    return cast(CommitAuthorizer, value)


def _require_validated_plan_admission(audit: AuditEntry) -> None:
    """Enforce ValidatedPlan-only admission at the writer boundary.

    The execution pipeline calls ``require_validated_plan`` and
    ``require_validation_issued_plan`` before invoking this writer. This
    boundary check ensures that a raw ``OperationPlan`` cannot bypass the
    admission gate even if ``write_execution_result`` is called directly,
    and makes the safety contract explicit at the API surface.

    Admission requirements:
      - ``audit.plan_id`` must be set (non‑empty string)
      - ``audit.ast_hash`` must be set (non‑empty string)
      - ``audit.source_path`` must be set (non‑empty string)
    """

    if not audit.plan_id:
        raise ExecutionError(
            "validated plan admission failed: missing plan_id",
            details={"audit": str(audit)},
        )
    if not audit.ast_hash:
        raise ExecutionError(
            "validated plan admission failed: missing ast_hash",
            details={"audit": str(audit)},
        )
    if not audit.source_path:
        raise ExecutionError(
            "validated plan admission failed: missing source_path",
            details={"audit": str(audit)},
        )


def _check_commit_context(
    authorizer: CommitAuthorizer,
    *,
    workbook_hash: str,
    workbook_id: str,
    plan_hash: str,
    output_path: Path,
) -> None:
    """Require a private reservation context match before any write proceeds.

    ``_matches_context`` is part of the writer's internal authorizer shape. The
    CP4 authority always supplies it; a callback without it fails closed instead
    of silently skipping workbook, plan and output-path binding checks.
    """

    matcher = getattr(authorizer, "_matches_context")
    try:
        matches = matcher(
            workbook_hash=workbook_hash,
            workbook_id=workbook_id,
            plan_hash=plan_hash,
            output_path=str(output_path),
        )
    except ExecutionError:
        raise
    if not matches:
        raise ExecutionError(
            "commit reservation does not match this workbook write",
            details={"commit_reason": "context_mismatch"},
        )


def _mark_post_replacement_failure(
    exc: BaseException,
    progress: _CommitProgress,
) -> BaseException:
    """Report uncertain output state without claiming a rollback."""

    if not progress.replacement_occurred:
        return exc
    existing_details = getattr(exc, "details", None)
    existing_reason = (
        existing_details.get("commit_reason")
        if isinstance(existing_details, dict)
        else None
    )
    reason = (
        "replacement_outcome_indeterminate"
        if existing_reason == "replacement_outcome_indeterminate"
        else "post_replacement_failure"
    )
    detail_message = (
        "output workbook replacement outcome is indeterminate; "
        "the output workbook may already have changed; no rollback is claimed"
        if reason == "replacement_outcome_indeterminate"
        else "the output workbook may already have changed; no rollback is claimed"
    )
    details = {
        "commit_reason": reason,
        "commit_outcome": "committed_unverified",
        "replacement_occurred": True,
        "rollback_claimed": False,
    }
    if isinstance(exc, ExcelAssistantError):
        exc.message = f"{exc.message}; {detail_message}"
        exc.details.update(details)
        return exc
    return ExecutionError(
        f"Commit failed after workbook replacement: {detail_message}",
        details={**details, "original_error": type(exc).__name__},
    )


def _results_helper_provenance(sheet_name: str) -> str:
    """Stable workbook-property value identifying one generated audit sheet."""

    return f"v1|{sheet_name.strip().casefold()}"


def _is_generated_results_helper(workbook: Workbook, existing_name: str) -> bool:
    """Require workbook provenance and exact headers before replacement."""

    provenance = _custom_property(workbook, _RESULTS_HELPER_PROPERTY)
    if provenance is None or provenance.value != _results_helper_provenance(existing_name):
        return False
    existing = workbook[existing_name]
    return tuple(
        existing.cell(row=1, column=index).value
        for index in range(1, len(_RESULTS_HEADERS) + 1)
    ) == _RESULTS_HEADERS


def _set_results_helper_provenance(workbook: Workbook, sheet_name: str) -> None:
    value = _results_helper_provenance(sheet_name)
    provenance = _custom_property(workbook, _RESULTS_HELPER_PROPERTY)
    if provenance is None:
        workbook.custom_doc_props.append(
            StringProperty(name=_RESULTS_HELPER_PROPERTY, value=value)
        )
    else:
        provenance.value = value


def _check_results_sheet_name(workbook: Workbook, config: AppConfig) -> None:
    """Reject user-owned worksheets colliding with the results helper."""

    name = config.write.results_sheet_name
    matching = next(
        (
            item
            for item in workbook.sheetnames
            if item.strip().casefold() == name.strip().casefold()
        ),
        None,
    )
    if matching is None or _is_generated_results_helper(workbook, matching):
        return
    existing = workbook[matching]
    actual = tuple(
        existing.cell(row=1, column=index).value
        for index in range(1, len(_RESULTS_HEADERS) + 1)
    )
    raise ConfigurationError(
        f"results helper sheet name {name!r} collides with an existing worksheet",
        details={
            "results_sheet_name": name,
            "existing_sheet": matching,
            "expected_header": list(_RESULTS_HEADERS),
            "actual_header": list(actual),
            "generated_helper": False,
        },
    )


# Generated helpers are identified by workbook provenance. Header equality
# alone is not sufficient: a real worksheet can share the same first row and
# must never be deleted as a helper.
_CHART_HELPER_PROPERTY = "excel_assistant_chart_helper"
_CHART_HELPER_MARKER_CELL = "ZZ1"
_CHART_HELPER_MARKER = "excel-assistant-chart-helper-v1"
_TABLE_HELPER_PROPERTY = "excel_assistant_table_helper"
_RESULTS_HELPER_PROPERTY = "excel_assistant_results_helper"

# A generated pivot helper is identified by workbook provenance plus an in-sheet
# marker. The exact header row at the configured anchor must also agree before an
# existing helper can be replaced. A further property binds the written workbook
# to the hash of the sidecar recipe that describes it.
_PIVOT_HELPER_PROPERTY = "excel_assistant_pivot_helper"
_PIVOT_ARTIFACT_PROPERTY = "excel_assistant_pivot_artifact"
_PIVOT_SOURCE_HASH_PROPERTY = "excel_assistant_pivot_source"
_PIVOT_HELPER_MARKER_CELL = "ZZ1"
_PIVOT_HELPER_MARKER = "excel-assistant-pivot-helper-v1"
_PIVOT_RECIPE_MARKER = "excel-assistant-static-pivot-recipe-v1"
_PIVOT_TRANSACTION_MARKER = "excel-assistant-pivot-transaction-v1"
_PIVOT_LOCK_MARKER = "excel-assistant-pivot-lock-v1\n"

_WRITER_CHART_TYPES = frozenset(
    {
        ChartType.BAR,
        ChartType.COLUMN,
        ChartType.LINE,
        ChartType.PIE,
        ChartType.DOUGHNUT,
        ChartType.AREA,
    }
)
_SINGLE_SERIES_WRITER_TYPES = frozenset({ChartType.PIE, ChartType.DOUGHNUT})
_CACHED_EXCEL_ERRORS = frozenset(
    {
        "#NULL!",
        "#DIV/0!",
        "#VALUE!",
        "#REF!",
        "#NAME?",
        "#NUM!",
        "#N/A",
        "#GETTING_DATA",
        "#SPILL!",
        "#CALC!",
        "#FIELD!",
        "#BLOCKED!",
        "#CONNECT!",
        "#BUSY!",
        "#UNKNOWN!",
    }
)


@dataclass(frozen=True)
class WriteOutcome:
    """What the safe writer actually did to disk."""

    output_path: Path
    write_policy: WritePolicy
    backup_path: Path | None
    formula_written: bool
    table_written: bool
    chart_written: bool
    pivot_written: bool
    recipe_written: bool
    warnings: tuple[str, ...]


@dataclass(frozen=True)
class _PivotTransaction:
    """Recovery record for the two-file workbook/sidecar commit."""

    path: Path
    output_path: Path
    recipe_path: Path
    old_workbook_path: Path | None
    old_recipe_path: Path | None
    old_workbook_hash: str | None
    old_recipe_hash: str | None
    new_workbook_path: Path
    new_recipe_path: Path
    new_workbook_hash: str
    new_recipe_hash: str


def resolve_output_path(
    source_path: str | Path,
    config: AppConfig,
    *,
    policy: WritePolicy | None = None,
) -> Path:
    """Return the destination implied by ``policy`` without touching disk."""

    path = Path(source_path).expanduser().resolve()
    chosen = policy or config.write.default_policy
    if chosen is WritePolicy.COPY_ONLY:
        suffix = config.write.output_suffix
        if not suffix:
            raise ConfigurationError("write.output_suffix must not be empty")
        destination = path.with_name(f"{path.stem}{suffix}{path.suffix}")
        if destination == path:
            raise ExecutionError(
                "copy-only output path must differ from the source workbook",
                details={"source_path": str(path)},
            )
        return destination
    return path


def resolve_pivot_recipe_path(
    output_path: str | Path,
    config: AppConfig,
) -> Path:
    """Return the deterministic sidecar path for one output workbook."""

    path = Path(output_path).expanduser().resolve()
    suffix = config.write.pivot_recipe_suffix
    if not is_valid_pivot_recipe_suffix(suffix):
        raise ConfigurationError(
            "write.pivot_recipe_suffix must be a safe single-filename .json suffix",
            details={"suffix": suffix},
        )
    return path.with_name(f"{path.stem}{suffix}")


def _pivot_transaction_path(recipe_path: Path) -> Path:
    return recipe_path.with_name(f"{recipe_path.stem}.txn.json")


def _pivot_lock_path(recipe_path: Path) -> Path:
    return recipe_path.with_name(f"{recipe_path.stem}.lock")


def _fsync_file(path: Path) -> None:
    """Best-effort flush; directories still cannot be fsynked on Windows."""

    try:
        with path.open("rb") as handle:
            os.fsync(handle.fileno())
    except OSError:
        pass


def _quarantine_stale_path(path: Path, label: str) -> Path:
    """Move an unrecognised recovery artifact aside without deleting it."""

    candidate = path.with_name(f"{path.stem}.{label}{path.suffix}")
    counter = 1
    while candidate.exists():
        candidate = path.with_name(f"{path.stem}.{label}-{counter}{path.suffix}")
        counter += 1
    try:
        os.replace(path, candidate)
    except OSError as exc:
        raise ExecutionError(
            f"Pivot recovery could not quarantine {path.name}",
            details={"path": str(path), "reason": type(exc).__name__},
        ) from exc
    return candidate


@contextmanager
def _pivot_commit_lock(lock_path: Path) -> Iterator[None]:
    """Serialise cooperative pivot writers for one output/recipe pair."""

    marker = _PIVOT_LOCK_MARKER.encode("utf-8")
    handle = None
    for _ in range(2):
        try:
            handle = lock_path.open("a+b")
        except PermissionError as exc:
            raise WorkbookLockedError(
                f"Pivot lock cannot be opened: {lock_path}",
                details={"path": str(lock_path)},
            ) from exc
        except OSError as exc:
            raise ExecutionError(
                f"Pivot lock could not be created: {lock_path}",
                details={"path": str(lock_path), "reason": type(exc).__name__},
            ) from exc
        try:
            handle.seek(0)
            existing = handle.read()
            if existing and existing != marker:
                handle.close()
                handle = None
                _quarantine_stale_path(lock_path, "stale")
                continue
            if not existing:
                handle.write(marker)
                handle.flush()
                os.fsync(handle.fileno())
            handle.seek(0)
            break
        except PermissionError as exc:
            if handle is not None:
                handle.close()
            raise WorkbookLockedError(
                f"Pivot lock is held for {lock_path}",
                details={"path": str(lock_path)},
            ) from exc
        except OSError as exc:
            if handle is not None:
                handle.close()
            raise ExecutionError(
                f"Pivot lock could not be initialized: {lock_path}",
                details={"path": str(lock_path), "reason": type(exc).__name__},
            ) from exc
    if handle is None:  # pragma: no cover - second attempt always opens or raises
        raise ExecutionError("Pivot lock could not be initialized")
    with handle:
        if os.name == "nt":
            import msvcrt

            try:
                msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
            except OSError as exc:
                raise WorkbookLockedError(
                    f"Another pivot write holds the lock for {lock_path}",
                    details={"path": str(lock_path)},
                ) from exc
            try:
                yield
            finally:
                handle.seek(0)
                try:
                    msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
                except OSError:
                    pass
        else:
            import fcntl

            try:
                fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
            except OSError as exc:
                raise WorkbookLockedError(
                    f"Another pivot write holds the lock for {lock_path}",
                    details={"path": str(lock_path)},
                ) from exc
            try:
                yield
            finally:
                try:
                    fcntl.flock(handle.fileno(), fcntl.LOCK_UN)
                except OSError:
                    pass


def _path_matches_hash(path: Path, expected: str) -> bool:
    return path.exists() and _file_sha256(path) == expected


def _snapshot_destination(destination: Path) -> str | None:
    """Return the destination hash at admission time, or None when absent."""

    if not destination.exists():
        return None
    return _file_sha256(destination)


def _check_destination_unchanged(destination: Path, snapshot: str | None) -> None:
    """Reject a destination that appeared, disappeared or changed during a write."""

    current = _snapshot_destination(destination)
    if current == snapshot:
        return
    raise OutputCollisionError(
        "The output workbook changed while the write was in progress.",
        details={
            "output_path": str(destination),
            "expected": snapshot,
            "actual": current,
        },
    )


def _reject_output_collision(
    destination: Path,
    snapshot: str | None,
    policy: OutputCollisionPolicy,
) -> None:
    """Fail early when strict collision rejection is configured."""

    if snapshot is None or policy is not OutputCollisionPolicy.REJECT:
        return
    raise OutputCollisionError(
        "The output workbook already exists and output collisions are rejected.",
        details={
            "output_path": str(destination),
            "policy": policy.value,
            "sha256": snapshot,
        },
    )


def _apply_output_collision_policy(
    destination: Path,
    config: AppConfig,
    *,
    snapshot: str | None,
    warnings: set[str],
) -> Path | None:
    """Handle an existing copy-only destination under the configured policy."""

    if snapshot is None:
        return None
    policy = config.write.output_collision_policy
    _reject_output_collision(destination, snapshot, policy)
    if policy is not OutputCollisionPolicy.BACKUP:  # pragma: no cover - enum guard
        raise ConfigurationError(
            "write.output_collision_policy has an unsupported value",
            details={"policy": str(policy)},
        )
    backup_path = _create_backup(destination, label="existing output workbook")
    warnings.add(_OUTPUT_COLLISION_BACKUP_WARNING)
    return backup_path


def _artifact_payload(path: Path | None, digest: str | None) -> dict[str, Any] | None:
    if path is None or digest is None:
        return None
    return {"path": str(path), "sha256": digest}


def _pivot_transaction_payload(transaction: _PivotTransaction) -> dict[str, Any]:
    return {
        "generated_by": _PIVOT_TRANSACTION_MARKER,
        "output_path": str(transaction.output_path),
        "recipe_path": str(transaction.recipe_path),
        "old_workbook": _artifact_payload(
            transaction.old_workbook_path, transaction.old_workbook_hash
        ),
        "old_recipe": _artifact_payload(
            transaction.old_recipe_path, transaction.old_recipe_hash
        ),
        "new_workbook": {
            "path": str(transaction.new_workbook_path),
            "sha256": transaction.new_workbook_hash,
        },
        "new_recipe": {
            "path": str(transaction.new_recipe_path),
            "sha256": transaction.new_recipe_hash,
        },
    }


def _write_pivot_transaction(transaction: _PivotTransaction) -> None:
    temp_path = _make_temp_path(transaction.path)
    try:
        temp_path.write_bytes(
            _canonical_pivot_json(_pivot_transaction_payload(transaction))
        )
        _fsync_file(temp_path)
        _atomic_replace(temp_path, transaction.path)
        temp_path = None
    finally:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)


def _parse_transaction_artifact(
    payload: dict[str, Any] | None,
    *,
    label: str,
    optional: bool,
) -> tuple[Path | None, str | None]:
    if payload is None:
        if optional:
            return None, None
        raise ExecutionError(f"pivot transaction has no {label} artifact")
    if not isinstance(payload, dict):
        raise ExecutionError(f"pivot transaction has an invalid {label} artifact")
    path_value = payload.get("path")
    digest = payload.get("sha256")
    if (
        not isinstance(path_value, str)
        or not isinstance(digest, str)
        or len(digest) != 64
    ):
        raise ExecutionError(f"pivot transaction has an invalid {label} artifact")
    return Path(path_value), digest


def _load_pivot_transaction(
    recipe_path: Path,
    output_path: Path,
) -> _PivotTransaction | None:
    path = _pivot_transaction_path(recipe_path)
    if not path.exists():
        return None
    try:
        payload = json.loads(path.read_bytes().decode("utf-8"))
    except (OSError, UnicodeError, ValueError) as exc:
        raise ExecutionError(
            "pivot transaction journal is unreadable",
            details={"path": str(path), "reason": type(exc).__name__},
        ) from exc
    if (
        not isinstance(payload, dict)
        or payload.get("generated_by") != _PIVOT_TRANSACTION_MARKER
        or payload.get("recipe_path") != str(recipe_path)
        or payload.get("output_path") != str(output_path)
    ):
        raise ExecutionError(
            "pivot transaction journal does not match its output pair",
            details={"path": str(path)},
        )
    old_workbook_path, old_workbook_hash = _parse_transaction_artifact(
        payload.get("old_workbook"), label="old workbook", optional=True
    )
    old_recipe_path, old_recipe_hash = _parse_transaction_artifact(
        payload.get("old_recipe"), label="old recipe", optional=True
    )
    new_workbook_path, new_workbook_hash = _parse_transaction_artifact(
        payload.get("new_workbook"), label="new workbook", optional=False
    )
    new_recipe_path, new_recipe_hash = _parse_transaction_artifact(
        payload.get("new_recipe"), label="new recipe", optional=False
    )
    assert new_workbook_path is not None and new_workbook_hash is not None
    assert new_recipe_path is not None and new_recipe_hash is not None
    return _PivotTransaction(
        path=path,
        output_path=output_path,
        recipe_path=recipe_path,
        old_workbook_path=old_workbook_path,
        old_recipe_path=old_recipe_path,
        old_workbook_hash=old_workbook_hash,
        old_recipe_hash=old_recipe_hash,
        new_workbook_path=new_workbook_path,
        new_recipe_path=new_recipe_path,
        new_workbook_hash=new_workbook_hash,
        new_recipe_hash=new_recipe_hash,
    )


def _restore_old_artifact(
    destination: Path,
    backup: Path | None,
    old_hash: str | None,
    *,
    label: str,
) -> None:
    if old_hash is None:
        if destination.exists():
            destination.unlink()
        return
    if backup is None or not backup.exists() or _file_sha256(backup) != old_hash:
        if _path_matches_hash(destination, old_hash):
            return
        raise ExecutionError(
            f"pivot transaction cannot restore its {label} artifact",
            details={"path": str(destination), "backup": str(backup)},
        )
    if not _path_matches_hash(destination, old_hash):
        _atomic_replace(backup, destination)


def _clear_pivot_transaction(transaction: _PivotTransaction) -> None:
    """Best-effort cleanup after a committed pair; never fail the write late."""

    paths = (
        transaction.path,
        transaction.old_workbook_path,
        transaction.old_recipe_path,
        transaction.new_workbook_path,
        transaction.new_recipe_path,
    )
    for path in paths:
        if path is None:
            continue
        try:
            path.unlink(missing_ok=True)
        except OSError:
            pass


def _quarantine_corrupt_journal(recipe_path: Path) -> None:
    """Sideline an unreadable journal while leaving the workbook pair intact."""

    journal = _pivot_transaction_path(recipe_path)
    if journal.exists():
        _quarantine_stale_path(journal, "corrupt")


def _stale_pivot_sidecar_after_commit(
    recipe_path: Path, output_path: Path, config: AppConfig
) -> bool:
    """Detect a committed workbook whose sidecar is from an earlier generation."""

    if not recipe_path.exists() or not output_path.exists():
        return False
    try:
        raw = _check_existing_pivot_recipe(recipe_path)
        artifact = _parse_pivot_recipe_artifact(recipe_path, raw, config)
        if artifact is None:
            return False
        workbook = _load_writable_workbook(
            output_path, output_path.suffix.lower() == ".xlsm"
        )
        try:
            artifact_property = _custom_property(workbook, _PIVOT_ARTIFACT_PROPERTY)
            if artifact_property is None:
                return False
            if artifact_property.value == artifact.artifact_hash:
                return False
            matching = next(
                (
                    item
                    for item in workbook.sheetnames
                    if item.strip().casefold() == artifact.sheet_name.strip().casefold()
                ),
                None,
            )
            if matching is None:
                return False
            return _is_generated_pivot_helper(
                workbook,
                matching,
                header_count=artifact.column_count,
                anchor_cell=artifact.anchor_cell,
            )
        finally:
            workbook.close()
    except (KeyError, TypeError, ValueError, OSError, UnicodeError, ExcelAssistantError):
        return False


def _recover_pivot_transaction(
    recipe_path: Path, output_path: Path, config: AppConfig
) -> None:
    try:
        transaction = _load_pivot_transaction(recipe_path, output_path)
    except ExecutionError:
        _quarantine_corrupt_journal(recipe_path)
        return
    if transaction is None:
        # A missing journal after a completed workbook replace leaves a valid
        # generated workbook paired with an older sidecar. Only quarantine the
        # sidecar when the workbook is still a generated pivot helper; a user
        # worksheet at that name must be rejected by normal validation instead.
        if _stale_pivot_sidecar_after_commit(recipe_path, output_path, config):
            _quarantine_stale_path(recipe_path, "quarantine")
        return
    if _path_matches_hash(
        transaction.output_path, transaction.new_workbook_hash
    ) and _path_matches_hash(transaction.recipe_path, transaction.new_recipe_hash):
        _clear_pivot_transaction(transaction)
        return
    _restore_old_artifact(
        transaction.output_path,
        transaction.old_workbook_path,
        transaction.old_workbook_hash,
        label="workbook",
    )
    _restore_old_artifact(
        transaction.recipe_path,
        transaction.old_recipe_path,
        transaction.old_recipe_hash,
        label="recipe",
    )
    _clear_pivot_transaction(transaction)


def _write_execution_result_impl(
    source_path: str | Path,
    audit: AuditEntry,
    *,
    config: AppConfig,
    policy: WritePolicy | None = None,
    formula: FormulaSpec | None = None,
    value: IndependentValue | None = None,
    table: TableResult | None = None,
    chart: ChartData | None = None,
    pivot_data: PivotData | None = None,
    pivot_artifact: PivotArtifact | None = None,
    output_path: str | Path | None = None,
    expected_workbook_hash: str | None = None,
    expected_workbook_id: str | None = None,
    commit_authorizer: CommitAuthorizer | None = None,
    progress: _CommitProgress | None = None,
) -> WriteOutcome:
    """Write a formula, optional result table and audit row under a write policy.

    ``policy`` is an explicit caller override; otherwise the configured default
    is used. ``COPY_ONLY`` never modifies the source file. Both in-place
    policies replace the source through a temporary file and ``os.replace``.
    When expected workbook identity is supplied, it is checked on open and again
    immediately before replacement. The destination hash is also rechecked at
    that point, so a stale or concurrently changed destination is rejected
    rather than silently replaced. A staged workbook is reopened through the
    archive-safe source gate before the atomic replace. Reservation checkpoints
    run before backup and immediately before replacement. Coordination is
    process-local and cannot prevent non-cooperative external edits.
    """

    if progress is None:
        progress = _CommitProgress()

    if chart is not None:
        _check_writer_chart(chart)
    if (pivot_data is None) != (pivot_artifact is None):
        raise ExecutionError(
            "pivot writes require both evaluated data and placement metadata",
            details={
                "pivot_data": pivot_data is not None,
                "pivot_artifact": pivot_artifact is not None,
            },
        )
    with open_workbook_source(source_path, config=config) as source:
        resolved_source = source.path
        is_macro_enabled = source.is_macro_enabled
        _check_expected_identity(
            source.sha256,
            source.workbook_id,
            resolved_source,
            expected_workbook_hash,
            expected_workbook_id,
        )

    chosen = policy or config.write.default_policy
    if output_path is None:
        destination = resolve_output_path(resolved_source, config, policy=chosen)
    else:
        destination = Path(output_path).expanduser().resolve()
        if chosen is WritePolicy.COPY_ONLY and destination == resolved_source:
            raise ExecutionError(
                "copy-only output path must differ from the source workbook",
                details={"source_path": str(resolved_source)},
            )
        if chosen is not WritePolicy.COPY_ONLY and destination != resolved_source:
            raise ExecutionError(
                "an in-place policy cannot write to a different output path",
                details={
                    "source_path": str(resolved_source),
                    "output_path": str(destination),
                    "write_policy": chosen.value,
                },
            )

    if destination.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ExecutionError(
            "output workbooks must use .xlsx or .xlsm",
            details={"output_path": str(destination), "suffix": destination.suffix},
        )

    if commit_authorizer is not None:
        commit_authorizer.validate("pre_backup")
        context_hash = expected_workbook_hash or source.sha256
        context_id = expected_workbook_id or source.workbook_id
        _check_commit_context(
            commit_authorizer,
            workbook_hash=context_hash,
            workbook_id=context_id,
            plan_hash=audit.ast_hash,
            output_path=destination,
        )

    destination_snapshot = _snapshot_destination(destination)
    if chosen is WritePolicy.COPY_ONLY:
        _reject_output_collision(
            destination, destination_snapshot, config.write.output_collision_policy
        )

    if chosen is WritePolicy.COPY_ONLY:
        _check_destination_helper_collisions(
            destination,
            config,
            chart=chart,
            table=table,
            pivot_data=pivot_data,
            pivot_artifact=pivot_artifact,
        )

    recipe_path: Path | None = None
    existing_recipe_bytes: bytes | None = None
    if pivot_data is not None and pivot_artifact is not None:
        recipe_path = _check_writer_pivot(
            pivot_data,
            pivot_artifact,
            config,
            audit=audit,
            source_hash=source.sha256,
            output_path=destination,
        )
        existing_recipe_bytes = _check_existing_pivot_recipe(recipe_path)

    in_place = chosen is not WritePolicy.COPY_ONLY
    if in_place:
        _probe_writable(resolved_source)

    workbook = _load_writable_workbook(resolved_source, is_macro_enabled)
    warnings: set[str] = set()
    collision_backup: Path | None = None
    try:
        _check_results_sheet_name(workbook, config)
        _check_chart_sheet_name(workbook, chart, config)
        _check_table_sheet_name(workbook, table, config)
        if pivot_data is not None and pivot_artifact is not None:
            _check_pivot_sheet_name(workbook, pivot_data, pivot_artifact, config)
            if recipe_path is not None:
                if destination == resolved_source:
                    _check_pivot_recipe_provenance(
                        workbook, recipe_path, existing_recipe_bytes, config
                    )
                elif existing_recipe_bytes is not None and not destination.exists():
                    _verify_orphan_pivot_recipe(
                        Workbook(),
                        recipe_path,
                        existing_recipe_bytes,
                        config,
                        source.sha256,
                    )
                elif existing_recipe_bytes is not None and destination.exists():
                    destination_workbook = _load_writable_workbook(
                        destination, destination.suffix.lower() == ".xlsm"
                    )
                    try:
                        if not _verify_orphan_pivot_recipe(
                            destination_workbook,
                            recipe_path,
                            existing_recipe_bytes,
                            config,
                            source.sha256,
                        ):
                            _check_pivot_recipe_provenance(
                                destination_workbook,
                                recipe_path,
                                existing_recipe_bytes,
                                config,
                            )
                    finally:
                        destination_workbook.close()
        if chosen is WritePolicy.COPY_ONLY:
            collision_backup = _apply_output_collision_policy(
                destination,
                config,
                snapshot=destination_snapshot,
                warnings=warnings,
            )
        if destination_snapshot is not None:
            warnings.add(_OUTPUT_COLLISION_REPLACED_WARNING)
    except BaseException:
        try:
            workbook.close()
        except Exception:  # do not mask the original preflight failure
            pass
        raise

    temp_path: Path | None = None
    recipe_temp_path: Path | None = None
    restore_path: Path | None = collision_backup
    transaction: _PivotTransaction | None = None
    transaction_paths: list[Path] = []
    journal_written = False
    had_destination = destination_snapshot is not None
    workbook_replaced = False
    recipe_written = False
    backup_path: Path | None = collision_backup
    committed = False
    try:
        # Static pivot summaries are written as values only; they never ask
        # Excel to recalculate anything on open.
        if pivot_data is None:
            _enable_full_recalculation(workbook)
        else:
            _disable_recalculation(workbook)
        formula_written = _write_formula(workbook, formula, warnings)
        _write_results_sheet(
            workbook,
            audit=audit,
            config=config,
            value=value,
            output_path=destination,
            policy=chosen,
            warnings=warnings,
        )
        table_written = _write_table(workbook, table, config, warnings)
        chart_written = _write_chart(workbook, chart, config, warnings)
        pivot_written = False
        if pivot_data is not None and pivot_artifact is not None:
            pivot_written = _write_pivot_sheet(
                workbook,
                pivot_data,
                pivot_artifact,
                config,
                warnings,
                source.sha256,
            )

        destination.parent.mkdir(parents=True, exist_ok=True)
        temp_path = _make_temp_path(destination)
        _save_workbook(workbook, temp_path)
        _fsync_file(temp_path)
        _verify_temp_workbook(
            temp_path,
            config,
            expected_macro_enabled=destination.suffix.lower() == ".xlsm",
        )

        if recipe_path is not None and pivot_artifact is not None:
            recipe_temp_path = _make_temp_path(recipe_path)
            _write_pivot_recipe_temp(recipe_temp_path, pivot_artifact)
            _fsync_file(recipe_temp_path)
            _confirm_pivot_recipe_unchanged(recipe_path, existing_recipe_bytes)

        if expected_workbook_hash or expected_workbook_id:
            current_hash = _file_sha256(resolved_source)
            _check_expected_identity(
                current_hash,
                f"wb_{current_hash[:32]}",
                resolved_source,
                expected_workbook_hash,
                expected_workbook_id,
            )
        _check_destination_unchanged(destination, destination_snapshot)

        if chosen is WritePolicy.IN_PLACE_WITH_BACKUP:
            if not config.write.create_backup_in_place:
                raise ConfigurationError(
                    "in-place writes require write.create_backup_in_place=true"
                )
            backup_path = _create_backup(resolved_source)
            restore_path = backup_path

        if (
            recipe_path is not None
            and pivot_artifact is not None
            and temp_path is not None
            and recipe_temp_path is not None
        ):
            old_workbook_path = (
                _copy_for_transaction(destination) if destination.exists() else None
            )
            old_recipe_path = (
                _copy_for_transaction(recipe_path) if recipe_path.exists() else None
            )
            transaction_paths = [
                path
                for path in (old_workbook_path, old_recipe_path)
                if path is not None
            ]
            transaction = _PivotTransaction(
                path=_pivot_transaction_path(recipe_path),
                output_path=destination,
                recipe_path=recipe_path,
                old_workbook_path=old_workbook_path,
                old_recipe_path=old_recipe_path,
                old_workbook_hash=(
                    _file_sha256(old_workbook_path)
                    if old_workbook_path is not None
                    else None
                ),
                old_recipe_hash=(
                    _file_sha256(old_recipe_path) if old_recipe_path is not None else None
                ),
                new_workbook_path=temp_path,
                new_recipe_path=recipe_temp_path,
                new_workbook_hash=_file_sha256(temp_path),
                new_recipe_hash=_file_sha256(recipe_temp_path),
            )
            _write_pivot_transaction(transaction)
            journal_written = True

        if commit_authorizer is not None:
            commit_authorizer.validate("pre_replace")

        try:
            _check_destination_unchanged(destination, destination_snapshot)
            _atomic_replace(temp_path, destination)
            workbook_replaced = True
            progress.replacement_occurred = True
            committed = True
            temp_path = None
            if recipe_temp_path is not None and recipe_path is not None:
                # Recheck immediately before the second replace so a concurrent
                # sidecar change during the workbook replace cannot be lost.
                _confirm_pivot_recipe_unchanged(recipe_path, existing_recipe_bytes)
                _atomic_replace(recipe_temp_path, recipe_path)
                recipe_written = True
                recipe_temp_path = None
            if transaction is not None:
                if not _path_matches_hash(destination, transaction.new_workbook_hash):
                    raise ExecutionError(
                        "pivot workbook changed after it was replaced",
                        details={"path": str(destination)},
                    )
                if recipe_path is not None and not _path_matches_hash(
                    recipe_path, transaction.new_recipe_hash
                ):
                    raise ExecutionError(
                        "pivot recipe changed after it was replaced",
                        details={"path": str(recipe_path)},
                    )
                _clear_pivot_transaction(transaction)
                transaction = None
        except ExcelAssistantError:
            if transaction is not None and recipe_path is not None:
                _recover_pivot_transaction(recipe_path, destination, config)
                transaction = None
                progress.rollback_confirmed = (
                    _snapshot_destination(destination) == destination_snapshot
                )
                workbook_replaced = False
            elif workbook_replaced:
                _restore_destination(destination, restore_path, had_destination)
                restore_path = None
                progress.rollback_confirmed = (
                    _snapshot_destination(destination) == destination_snapshot
                )
                workbook_replaced = False
            if backup_path is not None:
                try:
                    backup_path.unlink(missing_ok=True)
                except OSError:
                    pass
                backup_path = None
            raise
        if recipe_path is not None:
            warnings.add(
                "pivot-recipe-replaced"
                if existing_recipe_bytes is not None
                else "pivot-recipe-created"
            )

        combined = tuple(dict.fromkeys((*audit.warnings, *sorted(warnings))))
        return WriteOutcome(
            output_path=destination,
            write_policy=chosen,
            backup_path=backup_path,
            formula_written=formula_written,
            table_written=table_written,
            chart_written=chart_written,
            pivot_written=pivot_written and workbook_replaced,
            recipe_written=recipe_written,
            warnings=combined,
        )
    finally:
        workbook.close()
        pending_paths = [temp_path, recipe_temp_path]
        if not journal_written:
            pending_paths.extend(transaction_paths)
        for pending in pending_paths:
            if pending is None:
                continue
            try:
                pending.unlink(missing_ok=True)
            except OSError:
                pass
        if backup_path is not None and not committed:
            try:
                backup_path.unlink(missing_ok=True)
            except OSError:
                pass


def write_execution_result(
    source_path: str | Path,
    audit: AuditEntry,
    *,
    config: AppConfig,
    policy: WritePolicy | None = None,
    formula: FormulaSpec | None = None,
    value: IndependentValue | None = None,
    table: TableResult | None = None,
    chart: ChartData | None = None,
    pivot_data: PivotData | None = None,
    pivot_artifact: PivotArtifact | None = None,
    output_path: str | Path | None = None,
    expected_workbook_hash: str | None = None,
    expected_workbook_id: str | None = None,
    commit_authorizer: object | None = None,
) -> WriteOutcome:
    """Public writer entry point with process-local commit serialisation.

    Every write holds one process-local critical section. Pivot writes nest an
    advisory lock for the output recipe pair, recover any interrupted
    transaction, and recheck source/sidecar identity before commit. The locks
    protect cooperative in-process writers; an unrelated process that ignores
    them can still modify a file directly, so this is not a general file-system
    transaction. A supplied reservation is validated at backup, pre-replace and
    post-replace checkpoints and is released exactly once.
    """

    _require_validated_plan_admission(audit)

    authorizer = _require_commit_authorizer(commit_authorizer)
    progress = _CommitProgress()
    released = False

    def release(
        outcome: Literal[
            "committed",
            "committed_unverified",
            "rolled_back",
            "failed",
            "aborted",
        ],
    ) -> None:
        nonlocal released
        if authorizer is None or released:
            return
        released = True
        try:
            authorizer.release(outcome)
        except ExecutionError:  # never mask the write result with cleanup noise
            pass

    kwargs = {
        "config": config,
        "policy": policy,
        "formula": formula,
        "value": value,
        "table": table,
        "chart": chart,
        "pivot_data": pivot_data,
        "pivot_artifact": pivot_artifact,
        "output_path": output_path,
        "expected_workbook_hash": expected_workbook_hash,
        "expected_workbook_id": expected_workbook_id,
        "commit_authorizer": authorizer,
        "progress": progress,
    }
    try:
        with _WRITER_LOCK:
            if pivot_data is None or pivot_artifact is None:
                written = _write_execution_result_impl(source_path, audit, **kwargs)
            else:
                destination = (
                    Path(output_path).expanduser().resolve()
                    if output_path is not None
                    else resolve_output_path(source_path, config, policy=policy)
                )
                recipe_path = resolve_pivot_recipe_path(destination, config)
                with _pivot_commit_lock(_pivot_lock_path(recipe_path)):
                    _recover_pivot_transaction(recipe_path, destination, config)
                    written = _write_execution_result_impl(source_path, audit, **kwargs)
            if authorizer is not None:
                authorizer.validate("post_replace")
    except BaseException as exc:
        if progress.replacement_occurred:
            exc = _mark_post_replacement_failure(exc, progress)
        if progress.rollback_confirmed:
            release("rolled_back")
        elif progress.replacement_occurred:
            release("committed_unverified")
        else:
            release("failed")
        raise exc
    release("committed")
    return written


def _check_expected_identity(
    current_hash: str,
    current_id: str,
    path: Path,
    expected_hash: str | None,
    expected_id: str | None,
) -> None:
    mismatches: dict[str, object] = {}
    if expected_hash and current_hash != expected_hash:
        mismatches["workbook_hash"] = {
            "expected": expected_hash,
            "actual": current_hash,
        }
    if expected_id and current_id != expected_id:
        mismatches["workbook_id"] = {"expected": expected_id, "actual": current_id}
    if mismatches:
        raise StaleWorkbookError(
            f"Workbook changed before writing: {path}",
            details={"path": str(path), "mismatches": mismatches},
        )


def _file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _probe_writable(path: Path) -> None:
    try:
        with path.open("r+b"):
            pass
    except PermissionError as exc:
        raise WorkbookLockedError(
            f"Workbook is locked or not writable: {path}",
            details={"path": str(path)},
        ) from exc
    except OSError as exc:
        raise WorkbookError(
            f"Workbook could not be opened for writing: {path}",
            details={"path": str(path), "reason": str(exc)},
        ) from exc


def _load_writable_workbook(path: Path, is_macro_enabled: bool) -> Workbook:
    try:
        return load_workbook(
            filename=path,
            read_only=False,
            data_only=False,
            keep_vba=is_macro_enabled,
            keep_links=False,
        )
    except PermissionError as exc:
        raise WorkbookLockedError(
            f"Workbook is locked or not writable: {path}",
            details={"path": str(path)},
        ) from exc
    except (InvalidFileException, BadZipFile, KeyError, ValueError, ParseError) as exc:
        raise WorkbookError(
            f"Workbook could not be loaded for writing: {path}",
            details={"path": str(path), "reason": type(exc).__name__},
        ) from exc
    except OSError as exc:
        raise WorkbookError(
            f"Workbook could not be opened for writing: {path}",
            details={"path": str(path), "reason": str(exc)},
        ) from exc


def _enable_full_recalculation(workbook: Workbook) -> None:
    if workbook.calculation is None:
        workbook.calculation = CalcProperties(fullCalcOnLoad=True)
    else:
        workbook.calculation.fullCalcOnLoad = True


def _disable_recalculation(workbook: Workbook) -> None:
    """Keep a static pivot output from requesting an Excel recalculation."""

    if workbook.calculation is None:
        workbook.calculation = CalcProperties(
            calcMode="manual", fullCalcOnLoad=False, forceFullCalc=False
        )
    else:
        workbook.calculation.calcMode = "manual"
        workbook.calculation.fullCalcOnLoad = False
        workbook.calculation.forceFullCalc = False


def _write_formula(
    workbook: Workbook,
    formula: FormulaSpec | None,
    warnings: set[str],
) -> bool:
    if formula is None:
        return False
    if formula.target_cell is None:
        warnings.add("formula-not-written-without-target")
        return False
    try:
        target = parse_a1_cell(formula.target_cell, node_id="formula-target")
    except PlanningError as exc:
        raise ExecutionError(
            "generated formula has an invalid A1 target",
            details={"target_cell": formula.target_cell, "reason": exc.message},
        ) from exc
    if formula.target_sheet not in workbook.sheetnames:
        raise WorkbookStructureError(
            f"formula target sheet {formula.target_sheet!r} does not exist",
            details={
                "sheet": formula.target_sheet,
                "available_sheets": tuple(workbook.sheetnames),
            },
        )
    worksheet = workbook[formula.target_sheet]
    if not formula.formula.startswith("="):
        raise ExecutionError(
            "generated formula does not start with '='",
            details={"formula": formula.formula},
        )
    if formula.requires_legacy_array_entry:
        # Legacy Excel needs the CSE marker to array-evaluate nested IFERROR
        # masks. Keep the generated formula text unchanged; only the storage
        # form differs. ArrayFormula.text retains the leading '='.
        worksheet[target] = ArrayFormula(ref=target, text=formula.formula)
    else:
        worksheet[target] = formula.formula
    return True


def _write_results_sheet(
    workbook: Workbook,
    *,
    audit: AuditEntry,
    config: AppConfig,
    value: IndependentValue | None,
    output_path: Path,
    policy: WritePolicy,
    warnings: set[str],
) -> None:
    _check_results_sheet_name(workbook, config)
    configured_name = config.write.results_sheet_name
    matching = next(
        (
            item
            for item in workbook.sheetnames
            if item.strip().casefold() == configured_name.strip().casefold()
        ),
        None,
    )
    name = matching if matching is not None else configured_name
    worksheet = workbook[name] if matching is not None else workbook.create_sheet(name)
    if _sheet_is_empty(worksheet, len(_RESULTS_HEADERS)):
        for column, header in enumerate(_RESULTS_HEADERS, start=1):
            _write_text(worksheet.cell(row=1, column=column), header, warnings)
        row_index = 2
    else:
        row_index = worksheet.max_row + 1
        # Results sheets written before workbook_hash was added have a legacy
        # 11-column header. Fill in any missing headers without moving the old
        # columns or existing rows.
        for column, header in enumerate(_RESULTS_HEADERS, start=1):
            if worksheet.cell(row=1, column=column).value is None:
                _write_text(worksheet.cell(row=1, column=column), header, warnings)

    combined_warnings = tuple(dict.fromkeys((*audit.warnings, *sorted(warnings))))
    row: tuple[Any, ...] = (
        audit.run_id,
        audit.timestamp.isoformat(),
        audit.query,
        audit.plan_id,
        audit.ast_hash,
        audit.source_path,
        str(output_path),
        policy.value,
        audit.formula or "",
        _serialize_value(value),
        "|".join(combined_warnings),
        audit.workbook_hash or "",
    )
    for column, item in enumerate(row, start=1):
        _write_scalar(worksheet.cell(row=row_index, column=column), item, warnings)
    _set_results_helper_provenance(workbook, name)


def _chart_helper_provenance(sheet_name: str) -> str:
    """Stable workbook-property value identifying one generated helper sheet."""

    return f"v1|{sheet_name.strip().casefold()}"


def _custom_property(workbook: Workbook, name: str) -> Any | None:
    return next(
        (item for item in workbook.custom_doc_props.props if item.name == name),
        None,
    )


def _is_generated_chart_helper(
    workbook: Workbook,
    existing_name: str,
    expected_header: tuple[str, ...],
) -> bool:
    """Require provenance, in-sheet marker and header agreement before deletion."""

    provenance = _custom_property(workbook, _CHART_HELPER_PROPERTY)
    if provenance is None or provenance.value != _chart_helper_provenance(existing_name):
        return False
    existing = workbook[existing_name]
    if existing[_CHART_HELPER_MARKER_CELL].value != _CHART_HELPER_MARKER:
        return False
    actual = tuple(
        existing.cell(row=1, column=index).value
        for index in range(1, len(expected_header) + 1)
    )
    return actual == expected_header


def _set_chart_helper_provenance(workbook: Workbook, sheet_name: str) -> None:
    value = _chart_helper_provenance(sheet_name)
    provenance = _custom_property(workbook, _CHART_HELPER_PROPERTY)
    if provenance is None:
        workbook.custom_doc_props.append(
            StringProperty(name=_CHART_HELPER_PROPERTY, value=value)
        )
    else:
        provenance.value = value


def _table_helper_provenance(sheet_name: str) -> str:
    """Stable workbook-property value identifying one generated table sheet."""

    return f"v1|{sheet_name.strip().casefold()}"


def _is_generated_table_helper(
    workbook: Workbook,
    existing_name: str,
    expected_header: tuple[str, ...],
) -> bool:
    """Require workbook provenance and exact header before replacement."""

    provenance = _custom_property(workbook, _TABLE_HELPER_PROPERTY)
    if provenance is None or provenance.value != _table_helper_provenance(existing_name):
        return False
    existing = workbook[existing_name]
    actual = tuple(
        existing.cell(row=1, column=index).value
        for index in range(1, len(expected_header) + 1)
    )
    return actual == expected_header


def _set_table_helper_provenance(workbook: Workbook, sheet_name: str) -> None:
    value = _table_helper_provenance(sheet_name)
    provenance = _custom_property(workbook, _TABLE_HELPER_PROPERTY)
    if provenance is None:
        workbook.custom_doc_props.append(
            StringProperty(name=_TABLE_HELPER_PROPERTY, value=value)
        )
    else:
        provenance.value = value


def _write_table(
    workbook: Workbook,
    table: TableResult | None,
    config: AppConfig,
    warnings: set[str],
) -> bool:
    """Materialise an emitted table in its own deterministic worksheet."""

    if table is None:
        return False
    name = config.write.table_sheet_name
    if not name:
        raise ExecutionError("write.table_sheet_name must not be empty")
    matching = next(
        (
            item
            for item in workbook.sheetnames
            if item.strip().casefold() == name.strip().casefold()
        ),
        None,
    )
    if matching is not None:
        del workbook[matching]
        warnings.add("table-sheet-replaced")
    worksheet = workbook.create_sheet(name)
    for column, header in enumerate(table.columns, start=1):
        _write_text(worksheet.cell(row=1, column=column), header, warnings)
    for row_index, row in enumerate(table.rows, start=2):
        for column, item in enumerate(row, start=1):
            _write_scalar(worksheet.cell(row=row_index, column=column), item, warnings)
    _set_table_helper_provenance(workbook, name)
    return True


def _check_chart_sheet_name(
    workbook: Workbook,
    chart: ChartData | None,
    config: AppConfig,
) -> None:
    """Reject unsafe chart helper-sheet names before any workbook mutation.

    The configured chart sheet must not reuse the results or table helper
    sheet. An existing worksheet with that name is replaceable only when it is
    proven to be a generated chart helper: workbook provenance, the in-sheet
    marker and the exact header row must all agree. A genuine worksheet is
    refused without deletion even if its header matches the helper header.
    """

    if chart is None:
        return
    name = config.write.chart_sheet_name
    reserved = {
        config.write.results_sheet_name.strip().casefold(),
        config.write.table_sheet_name.strip().casefold(),
    }
    if name.strip().casefold() in reserved:
        raise ConfigurationError(
            "write.chart_sheet_name must differ from the results and table sheet names",
            details={
                "chart_sheet_name": name,
                "results_sheet_name": config.write.results_sheet_name,
                "table_sheet_name": config.write.table_sheet_name,
            },
        )

    expected = (chart.category_header, *chart.value_headers)
    for existing_name in workbook.sheetnames:
        if existing_name.strip().casefold() != name.strip().casefold():
            continue
        existing = workbook[existing_name]
        actual = tuple(
            existing.cell(row=1, column=index).value
            for index in range(1, len(expected) + 1)
        )
        if not _is_generated_chart_helper(workbook, existing_name, expected):
            raise ConfigurationError(
                f"chart helper sheet name {name!r} collides with an existing worksheet",
                details={
                    "chart_sheet_name": name,
                    "existing_sheet": existing_name,
                    "expected_header": list(expected),
                    "actual_header": list(actual),
                    "generated_helper": False,
                },
            )
        return


def _check_table_sheet_name(
    workbook: Workbook,
    table: TableResult | None,
    config: AppConfig,
) -> None:
    """Reject unsafe table helper-sheet names before any workbook mutation."""

    if table is None:
        return
    name = config.write.table_sheet_name
    reserved = {
        config.write.results_sheet_name.strip().casefold(),
        config.write.chart_sheet_name.strip().casefold(),
        config.write.pivot_sheet_name.strip().casefold(),
    }
    if name.strip().casefold() in reserved:
        raise ConfigurationError(
            "write.table_sheet_name must differ from the other helper sheets",
            details={"table_sheet_name": name},
        )
    expected = tuple(table.columns)
    for existing_name in workbook.sheetnames:
        if existing_name.strip().casefold() != name.strip().casefold():
            continue
        existing = workbook[existing_name]
        actual = tuple(
            existing.cell(row=1, column=index).value
            for index in range(1, len(expected) + 1)
        )
        if not _is_generated_table_helper(workbook, existing_name, expected):
            raise ConfigurationError(
                f"table helper sheet name {name!r} collides with an existing worksheet",
                details={
                    "table_sheet_name": name,
                    "existing_sheet": existing_name,
                    "expected_header": list(expected),
                    "actual_header": list(actual),
                    "generated_helper": False,
                },
            )
        return


def _check_writer_chart(chart: ChartData) -> None:
    """Enforce writer-side chart vocabulary and series shape independently."""

    if chart.chart_type not in _WRITER_CHART_TYPES:
        raise ExecutionError(
            f"writer does not support {chart.chart_type.value} charts",
            details={"chart_type": chart.chart_type.value, "node_id": chart.node_id},
        )
    if not chart.series:
        raise ExecutionError(
            "chart has no value series to write",
            details={"node_id": chart.node_id},
        )
    if len(chart.series) != len(chart.value_headers):
        raise ExecutionError(
            "chart value headers and series must have equal length",
            details={
                "node_id": chart.node_id,
                "value_headers": len(chart.value_headers),
                "series": len(chart.series),
            },
        )
    for category in chart.categories:
        if (
            isinstance(category, str)
            and category.strip().upper() in _CACHED_EXCEL_ERRORS
        ):
            raise ExecutionError(
                f"chart category contains a cached Excel error: {category}",
                details={"node_id": chart.node_id, "category": category},
            )
    for series in chart.series:
        for value in series.values:
            if (
                isinstance(value, str)
                and value.strip().upper() in _CACHED_EXCEL_ERRORS
            ):
                raise ExecutionError(
                    f"chart value contains a cached Excel error: {value}",
                    details={
                        "node_id": chart.node_id,
                        "series": series.name,
                        "value": value,
                    },
                )
    if (
        chart.chart_type in _SINGLE_SERIES_WRITER_TYPES
        and len(chart.series) != 1
    ):
        raise ExecutionError(
            f"{chart.chart_type.value} charts require exactly one value series",
            details={
                "node_id": chart.node_id,
                "chart_type": chart.chart_type.value,
                "series": len(chart.series),
            },
        )


def _canonical_pivot_json(payload: dict[str, Any]) -> bytes:
    try:
        text = json.dumps(
            payload,
            ensure_ascii=False,
            sort_keys=True,
            separators=(",", ":"),
            allow_nan=False,
        )
    except (TypeError, ValueError, OverflowError) as exc:
        raise ExecutionError(
            "pivot recipe cannot be serialized as deterministic JSON",
            details={"reason": type(exc).__name__},
        ) from exc
    return text.encode("utf-8")


def _pivot_recipe_payload(artifact: PivotArtifact) -> dict[str, Any]:
    """Canonical sidecar payload binding the recipe to its workbook placement."""

    payload = artifact.recipe.model_dump(mode="json")
    payload["generated_by"] = _PIVOT_RECIPE_MARKER
    payload["recipe_hash"] = artifact.recipe_hash
    payload["artifact_hash"] = artifact.artifact_hash
    payload["static_summary"] = True
    payload["artifact"] = {
        "sheet_name": artifact.sheet_name,
        "anchor_cell": artifact.anchor_cell,
        "row_count": artifact.row_count,
        "column_count": artifact.column_count,
        "cell_count": artifact.cell_count,
        "recipe_path": artifact.recipe_path,
    }
    return payload


def _pivot_helper_provenance(sheet_name: str) -> str:
    """Identify a writer-generated helper sheet independently of its contents."""

    return f"v1|{sheet_name.strip().casefold()}"


def _a1_coordinates(reference: str, *, node_id: str) -> tuple[int, int]:
    try:
        canonical = parse_a1_cell(reference, node_id=node_id)
    except PlanningError as exc:
        raise ExecutionError(
            "pivot anchor is not a valid A1 reference",
            details={"anchor_cell": reference, "reason": exc.message},
        ) from exc
    match = re.fullmatch(r"([A-Z]+)([1-9][0-9]*)", canonical)
    if match is None:  # pragma: no cover - parse_a1_cell guarantees this shape
        raise ExecutionError("pivot anchor is not a valid A1 reference")
    return column_index_from_string(match.group(1)), int(match.group(2))


def _pivot_marker_cell(anchor_cell: str, header_count: int) -> str:
    column, _ = _a1_coordinates(anchor_cell, node_id="pivot-anchor")
    marker_column = max(702, column + header_count)
    marker_column = min(marker_column, EXCEL_MAX_COL)
    return f"{get_column_letter(marker_column)}1"


def _pivot_header_at(
    worksheet: Any, anchor_cell: str, width: int
) -> tuple[Any, ...]:
    column, row = _a1_coordinates(anchor_cell, node_id="pivot-anchor")
    return tuple(
        worksheet.cell(row=row, column=column + offset).value
        for offset in range(width)
    )


def _check_writer_pivot(
    data: PivotData,
    artifact: PivotArtifact,
    config: AppConfig,
    *,
    audit: AuditEntry,
    source_hash: str,
    output_path: Path,
) -> Path:
    """Reject inconsistent pivot metadata before any file is touched."""

    recipe_path = resolve_pivot_recipe_path(output_path, config)
    if data.output_mode is not OutputMode.SUMMARY_TABLE:
        raise ExecutionError(
            "only summary_table pivot output can be written",
            details={"output_mode": data.output_mode.value},
        )
    if artifact.sheet_name != config.write.pivot_sheet_name:
        raise ConfigurationError(
            "pivot artifact sheet must be the configured helper sheet",
            details={
                "artifact_sheet": artifact.sheet_name,
                "configured_sheet": config.write.pivot_sheet_name,
            },
        )
    anchor_column, anchor_row = _a1_coordinates(
        artifact.anchor_cell, node_id="pivot-artifact"
    )
    configured_column, configured_row = _a1_coordinates(
        config.write.pivot_anchor_cell, node_id="write.pivot_anchor_cell"
    )
    if (anchor_column, anchor_row) != (configured_column, configured_row):
        raise ConfigurationError(
            "pivot artifact anchor must be the configured helper anchor",
            details={
                "artifact_anchor": artifact.anchor_cell,
                "configured_anchor": config.write.pivot_anchor_cell,
            },
        )
    # One trailing column is reserved for the in-sheet helper marker, so the
    # summary itself must not occupy the final worksheet column.
    if anchor_column + data.column_count > EXCEL_MAX_COL or (
        anchor_row + data.row_count > EXCEL_MAX_ROW
    ):
        raise ExecutionError(
            "pivot summary does not fit on one worksheet",
            details={
                "anchor_cell": artifact.anchor_cell,
                "row_count": data.row_count,
                "column_count": data.column_count,
            },
        )
    if artifact.recipe_path != str(recipe_path):
        raise ConfigurationError(
            "pivot artifact recipe path does not match the deterministic sidecar",
            details={
                "artifact_recipe_path": artifact.recipe_path,
                "expected_recipe_path": str(recipe_path),
            },
        )
    if (
        artifact.row_count != data.row_count
        or artifact.column_count != data.column_count
        or artifact.cell_count != data.cell_count
    ):
        raise ExecutionError(
            "pivot artifact counts do not match the evaluated summary",
            details={
                "artifact": {
                    "row_count": artifact.row_count,
                    "column_count": artifact.column_count,
                    "cell_count": artifact.cell_count,
                },
                "data": {
                    "row_count": data.row_count,
                    "column_count": data.column_count,
                    "cell_count": data.cell_count,
                },
            },
        )
    expected_recipe = PivotRecipe(
        source_sheet=data.source_sheet,
        source_hash=source_hash,
        plan_hash=audit.ast_hash,
        data_hash=data.content_hash,
        row_fields=data.row_fields,
        column_fields=data.column_fields,
        value_fields=data.value_fields,
        filters=data.filters,
        totals=data.totals,
        output_mode=data.output_mode,
        cell_count=data.cell_count,
    )
    if artifact.recipe != expected_recipe:
        raise ExecutionError(
            "pivot recipe does not match the evaluated summary and source",
            details={
                "expected_recipe_hash": expected_recipe.recipe_hash,
                "actual_recipe_hash": artifact.recipe_hash,
            },
        )
    return recipe_path


def _check_existing_pivot_recipe(path: Path) -> bytes | None:
    if not path.exists():
        return None
    try:
        raw = path.read_bytes()
        payload = json.loads(raw.decode("utf-8"))
    except (OSError, UnicodeError, ValueError) as exc:
        raise ExecutionError(
            f"pivot recipe path collides with an existing file: {path}",
            details={"path": str(path), "reason": type(exc).__name__},
        ) from exc
    if not isinstance(payload, dict) or payload.get("generated_by") != _PIVOT_RECIPE_MARKER:
        raise ExecutionError(
            f"pivot recipe path collides with an existing file: {path}",
            details={"path": str(path), "generated_helper": False},
        )
    return raw


def _is_generated_pivot_helper(
    workbook: Workbook,
    existing_name: str,
    *,
    header_count: int,
    anchor_cell: str,
    expected_header: tuple[str, ...] | None = None,
) -> bool:
    provenance = _custom_property(workbook, _PIVOT_HELPER_PROPERTY)
    if provenance is None or provenance.value != _pivot_helper_provenance(
        existing_name
    ):
        return False
    existing = workbook[existing_name]
    marker_cell = _pivot_marker_cell(anchor_cell, header_count)
    if existing[marker_cell].value != _PIVOT_HELPER_MARKER:
        return False
    if expected_header is None:
        return True
    return _pivot_header_at(existing, anchor_cell, len(expected_header)) == expected_header


def _set_pivot_helper_provenance(
    workbook: Workbook, sheet_name: str, artifact_hash: str, source_hash: str
) -> None:
    helper_value = _pivot_helper_provenance(sheet_name)
    helper = _custom_property(workbook, _PIVOT_HELPER_PROPERTY)
    if helper is None:
        workbook.custom_doc_props.append(
            StringProperty(name=_PIVOT_HELPER_PROPERTY, value=helper_value)
        )
    else:
        helper.value = helper_value
    artifact = _custom_property(workbook, _PIVOT_ARTIFACT_PROPERTY)
    if artifact is None:
        workbook.custom_doc_props.append(
            StringProperty(name=_PIVOT_ARTIFACT_PROPERTY, value=artifact_hash)
        )
    else:
        artifact.value = artifact_hash
    recorded_source = _custom_property(workbook, _PIVOT_SOURCE_HASH_PROPERTY)
    if recorded_source is None:
        workbook.custom_doc_props.append(
            StringProperty(name=_PIVOT_SOURCE_HASH_PROPERTY, value=source_hash)
        )
    else:
        recorded_source.value = source_hash


def _confirm_pivot_recipe_unchanged(
    path: Path, expected_bytes: bytes | None
) -> None:
    if expected_bytes is None:
        if path.exists():
            raise ExecutionError(
                "pivot recipe appeared before the workbook could be replaced",
                details={"path": str(path)},
            )
        return
    try:
        current = path.read_bytes()
    except OSError as exc:
        raise ExecutionError(
            f"pivot recipe could not be rechecked: {path}",
            details={"path": str(path), "reason": type(exc).__name__},
        ) from exc
    if current != expected_bytes:
        raise ExecutionError(
            "pivot recipe changed before the workbook could be replaced",
            details={"path": str(path)},
        )


def _parse_pivot_recipe_artifact(
    path: Path,
    expected_bytes: bytes | None,
    config: AppConfig,
) -> PivotArtifact | None:
    """Validate a generated sidecar without consulting any workbook."""

    if expected_bytes is None:
        return None
    try:
        payload = json.loads(expected_bytes.decode("utf-8"))
        recipe = PivotRecipe.model_validate(payload)
        artifact_payload = payload.get("artifact")
        if not isinstance(artifact_payload, dict):
            raise ValueError("missing artifact metadata")
        artifact = PivotArtifact(
            sheet_name=artifact_payload["sheet_name"],
            anchor_cell=artifact_payload["anchor_cell"],
            recipe=recipe,
            row_count=artifact_payload["row_count"],
            column_count=artifact_payload["column_count"],
            cell_count=artifact_payload["cell_count"],
            recipe_path=artifact_payload["recipe_path"],
        )
    except (KeyError, TypeError, ValueError) as exc:
        raise ExecutionError(
            f"pivot recipe path contains an invalid generated recipe: {path}",
            details={"path": str(path), "reason": type(exc).__name__},
        ) from exc
    if (
        payload.get("generated_by") != _PIVOT_RECIPE_MARKER
        or payload.get("recipe_hash") != recipe.recipe_hash
        or payload.get("artifact_hash") != artifact.artifact_hash
    ):
        raise ExecutionError(
            f"pivot recipe path contains an inconsistent generated recipe: {path}",
            details={"path": str(path)},
        )
    if artifact.sheet_name != config.write.pivot_sheet_name:
        raise ConfigurationError(
            "pivot recipe belongs to a different configured helper sheet",
            details={
                "recipe_sheet": artifact.sheet_name,
                "configured_sheet": config.write.pivot_sheet_name,
            },
        )
    if artifact.recipe_path != str(path):
        raise ExecutionError(
            "pivot recipe path does not match its deterministic sidecar",
            details={
                "recipe_path": artifact.recipe_path,
                "expected_path": str(path),
            },
        )
    artifact_column, artifact_row = _a1_coordinates(
        artifact.anchor_cell, node_id="pivot-recipe"
    )
    configured_column, configured_row = _a1_coordinates(
        config.write.pivot_anchor_cell, node_id="write.pivot_anchor_cell"
    )
    if (artifact_column, artifact_row) != (configured_column, configured_row):
        raise ConfigurationError(
            "pivot recipe belongs to a different configured helper anchor",
            details={
                "recipe_anchor": artifact.anchor_cell,
                "configured_anchor": config.write.pivot_anchor_cell,
            },
        )
    return artifact


def _verify_orphan_pivot_recipe(
    workbook: Workbook,
    path: Path,
    expected_bytes: bytes | None,
    config: AppConfig,
    source_hash: str,
) -> bool:
    """Verify an orphan sidecar without mutating it before the commit succeeds."""

    artifact = _parse_pivot_recipe_artifact(path, expected_bytes, config)
    if artifact is None:
        return False
    if artifact.recipe.source_hash != source_hash:
        raise ExecutionError(
            "pivot recipe belongs to a different source workbook",
            details={
                "path": str(path),
                "expected_source_hash": source_hash,
                "recipe_source_hash": artifact.recipe.source_hash,
            },
        )
    artifact_property = _custom_property(workbook, _PIVOT_ARTIFACT_PROPERTY)
    if artifact_property is not None:
        return False
    matching = next(
        (
            item
            for item in workbook.sheetnames
            if item.strip().casefold() == artifact.sheet_name.strip().casefold()
        ),
        None,
    )
    if matching is not None and _is_generated_pivot_helper(
        workbook,
        matching,
        header_count=artifact.column_count,
        anchor_cell=artifact.anchor_cell,
    ):
        return False
    return True


def _check_pivot_recipe_provenance(
    workbook: Workbook,
    path: Path,
    expected_bytes: bytes | None,
    config: AppConfig,
) -> None:
    """Allow sidecar replacement only for a consistent writer-generated pair."""

    _confirm_pivot_recipe_unchanged(path, expected_bytes)
    artifact = _parse_pivot_recipe_artifact(path, expected_bytes, config)
    if artifact is None:
        return
    recorded_source = _custom_property(workbook, _PIVOT_SOURCE_HASH_PROPERTY)
    if recorded_source is None:
        raise ExecutionError(
            "pivot recipe has no recorded source identity",
            details={"path": str(path)},
        )
    if artifact.recipe.source_hash != recorded_source.value:
        raise ExecutionError(
            "pivot recipe belongs to a different source workbook",
            details={
                "path": str(path),
                "expected_source_hash": recorded_source.value,
                "recipe_source_hash": artifact.recipe.source_hash,
            },
        )
    artifact_property = _custom_property(workbook, _PIVOT_ARTIFACT_PROPERTY)
    if artifact_property is None or artifact_property.value != artifact.artifact_hash:
        raise ExecutionError(
            "pivot recipe does not match the workbook's generated pivot artifact",
            details={"path": str(path)},
        )
    matching = next(
        (
            item
            for item in workbook.sheetnames
            if item.strip().casefold() == artifact.sheet_name.strip().casefold()
        ),
        None,
    )
    if matching is None or not _is_generated_pivot_helper(
        workbook,
        matching,
        header_count=artifact.column_count,
        anchor_cell=artifact.anchor_cell,
    ):
        raise ExecutionError(
            "pivot recipe does not match a generated pivot worksheet",
            details={"path": str(path), "sheet": artifact.sheet_name},
        )


def _check_destination_helper_collisions(
    destination: Path,
    config: AppConfig,
    *,
    chart: ChartData | None,
    table: TableResult | None,
    pivot_data: PivotData | None,
    pivot_artifact: PivotArtifact | None,
) -> None:
    """Reject unowned helper sheets already present in a COPY_ONLY destination."""

    if not destination.exists():
        return
    workbook = _load_writable_workbook(
        destination, destination.suffix.lower() == ".xlsm"
    )
    try:
        if pivot_data is not None and pivot_artifact is not None:
            _check_pivot_sheet_name(workbook, pivot_data, pivot_artifact, config)
        _check_chart_sheet_name(workbook, chart, config)
        _check_table_sheet_name(workbook, table, config)
        _check_results_sheet_name(workbook, config)
    finally:
        workbook.close()


def _check_pivot_sheet_name(
    workbook: Workbook,
    data: PivotData,
    artifact: PivotArtifact,
    config: AppConfig,
) -> None:
    """Refuse any user worksheet collision before the pivot helper is replaced."""

    name = artifact.sheet_name
    reserved = {
        config.write.results_sheet_name.strip().casefold(),
        config.write.table_sheet_name.strip().casefold(),
        config.write.chart_sheet_name.strip().casefold(),
    }
    if name.strip().casefold() in reserved:
        raise ConfigurationError(
            "write.pivot_sheet_name must differ from the other helper sheets",
            details={"pivot_sheet_name": name},
        )
    matching = next(
        (
            item
            for item in workbook.sheetnames
            if item.strip().casefold() == name.strip().casefold()
        ),
        None,
    )
    if matching is None:
        return
    actual = _pivot_header_at(
        workbook[matching], artifact.anchor_cell, len(data.headers)
    )
    if not _is_generated_pivot_helper(
        workbook,
        matching,
        header_count=data.column_count,
        anchor_cell=artifact.anchor_cell,
        expected_header=data.headers,
    ):
        raise ConfigurationError(
            f"pivot helper sheet name {name!r} collides with an existing worksheet",
            details={
                "pivot_sheet_name": name,
                "existing_sheet": matching,
                "expected_header": list(data.headers),
                "actual_header": list(actual),
                "generated_helper": False,
            },
        )


def _write_pivot_sheet(
    workbook: Workbook,
    data: PivotData,
    artifact: PivotArtifact,
    config: AppConfig,
    warnings: set[str],
    source_hash: str,
) -> bool:
    """Materialise a static summary table as values in a helper worksheet."""

    _check_pivot_sheet_name(workbook, data, artifact, config)
    name = artifact.sheet_name
    matching = next(
        (
            item
            for item in workbook.sheetnames
            if item.strip().casefold() == name.strip().casefold()
        ),
        None,
    )
    if matching is not None:
        del workbook[matching]
        warnings.add("pivot-sheet-replaced")
    else:
        warnings.add("pivot-sheet-created")
    worksheet = workbook.create_sheet(name)
    column, row = _a1_coordinates(
        artifact.anchor_cell, node_id="pivot-artifact"
    )
    for offset, header in enumerate(data.headers):
        _write_text(
            worksheet.cell(row=row, column=column + offset), header, warnings
        )
    for row_offset, items in enumerate(data.cells, start=1):
        for column_offset, item in enumerate(items):
            _write_scalar(
                worksheet.cell(
                    row=row + row_offset, column=column + column_offset
                ),
                item,
                warnings,
            )
    _write_text(
        worksheet[_pivot_marker_cell(artifact.anchor_cell, data.column_count)],
        _PIVOT_HELPER_MARKER,
        warnings,
    )
    _set_pivot_helper_provenance(
        workbook, name, artifact.artifact_hash, source_hash
    )
    warnings.add("static-pivot-summary")
    return True


def _write_pivot_recipe_temp(path: Path, artifact: PivotArtifact) -> None:
    payload = _pivot_recipe_payload(artifact)
    raw = _canonical_pivot_json(payload)
    try:
        path.write_bytes(raw)
    except PermissionError as exc:
        raise WorkbookLockedError(
            f"Workbook or sidecar is locked and cannot be written: {path}",
            details={"path": str(path)},
        ) from exc
    except OSError as exc:
        raise ExecutionError(
            "The pivot recipe could not be written",
            details={"path": str(path), "reason": type(exc).__name__},
        ) from exc


def _copy_for_rollback(source: Path, destination: Path) -> None:
    try:
        shutil.copy2(source, destination)
    except PermissionError as exc:
        raise WorkbookLockedError(
            f"Workbook is locked and cannot be preserved for rollback: {source}",
            details={"path": str(source)},
        ) from exc
    except OSError as exc:
        raise ExecutionError(
            "The output workbook could not be preserved for rollback",
            details={
                "source": str(source),
                "destination": str(destination),
                "reason": type(exc).__name__,
            },
        ) from exc


def _copy_for_transaction(source: Path) -> Path:
    destination = _make_temp_path(source)
    try:
        shutil.copy2(source, destination)
        _fsync_file(destination)
        return destination
    except PermissionError as exc:
        destination.unlink(missing_ok=True)
        raise WorkbookLockedError(
            f"Workbook or sidecar is locked and cannot be preserved: {source}",
            details={"path": str(source)},
        ) from exc
    except OSError as exc:
        destination.unlink(missing_ok=True)
        raise ExecutionError(
            "The output pair could not be preserved for recovery",
            details={"source": str(source), "reason": type(exc).__name__},
        ) from exc


def _restore_destination(
    destination: Path, restore_path: Path | None, had_destination: bool
) -> None:
    try:
        if had_destination:
            if restore_path is None:  # pragma: no cover - defensive
                raise ExecutionError(
                    "output workbook could not be restored after a failed write",
                    details={"path": str(destination)},
                )
            _atomic_replace(restore_path, destination)
        else:
            destination.unlink(missing_ok=True)
    except OSError as exc:
        raise ExecutionError(
            "output workbook could not be restored after a failed write",
            details={"path": str(destination), "reason": type(exc).__name__},
        ) from exc


def _make_chart_object(chart: ChartData, data: Reference, categories: Reference) -> Any:
    """Create the actual Excel chart class for one evaluated chart payload."""

    if chart.chart_type is ChartType.LINE:
        chart_object: Any = LineChart()
    elif chart.chart_type is ChartType.PIE:
        chart_object = PieChart()
    elif chart.chart_type is ChartType.DOUGHNUT:
        chart_object = DoughnutChart()
    elif chart.chart_type is ChartType.AREA:
        chart_object = AreaChart()
    else:
        bar = BarChart()
        bar.type = "col" if chart.chart_type is ChartType.COLUMN else "bar"
        chart_object = bar
    chart_object.add_data(data, titles_from_data=True)
    chart_object.set_categories(categories)
    chart_object.title = chart.title
    if chart.chart_type not in _SINGLE_SERIES_WRITER_TYPES:
        chart_object.x_axis.title = chart.category_header
        chart_object.y_axis.title = " / ".join(chart.value_headers)
    return chart_object


def _write_chart(
    workbook: Workbook,
    chart: ChartData | None,
    config: AppConfig,
    warnings: set[str],
) -> bool:
    """Materialise chart data and one real chart object in a helper sheet."""

    if chart is None:
        return False
    _check_writer_chart(chart)
    name = config.write.chart_sheet_name
    if not name:
        raise ExecutionError("write.chart_sheet_name must not be empty")
    matching = next(
        (
            item
            for item in workbook.sheetnames
            if item.strip().casefold() == name.strip().casefold()
        ),
        None,
    )
    if matching is not None:
        del workbook[matching]
        warnings.add("chart-sheet-replaced")
    worksheet = workbook.create_sheet(name)

    headers = (chart.category_header, *chart.value_headers)
    for column, header in enumerate(headers, start=1):
        _write_text(worksheet.cell(row=1, column=column), header, warnings)
    _write_text(worksheet[_CHART_HELPER_MARKER_CELL], _CHART_HELPER_MARKER, warnings)
    _set_chart_helper_provenance(workbook, name)
    for row_index, category in enumerate(chart.categories, start=2):
        _write_scalar(worksheet.cell(row=row_index, column=1), category, warnings)
        for column, series in enumerate(chart.series, start=2):
            _write_scalar(
                worksheet.cell(row=row_index, column=column),
                series.values[row_index - 2],
                warnings,
            )

    last_row = len(chart.categories) + 1
    last_column = len(chart.value_headers) + 1
    data = Reference(
        worksheet,
        min_col=2,
        max_col=last_column,
        min_row=1,
        max_row=last_row,
    )
    categories = Reference(worksheet, min_col=1, min_row=2, max_row=last_row)
    chart_object = _make_chart_object(chart, data, categories)
    anchor = parse_a1_cell(
        config.write.chart_anchor_cell, node_id=chart.node_id
    )
    worksheet.add_chart(chart_object, anchor)
    return True


def _sheet_is_empty(worksheet: Any, width: int) -> bool:
    if worksheet.max_row > 1:
        return False
    return all(worksheet.cell(row=1, column=index).value is None for index in range(1, width + 1))


def _write_scalar(cell: Any, value: Any, warnings: set[str]) -> None:
    if value is None:
        cell.value = None
    elif isinstance(value, str):
        _write_text(cell, value, warnings)
    else:
        cell.value = value


def _write_text(cell: Any, value: str, warnings: set[str]) -> None:
    cleaned = _CONTROL_CHARS.sub("", value)
    if cleaned != value:
        warnings.add("control-characters-removed")
    cell.value = cleaned
    if cleaned.startswith(_UNSAFE_TEXT_PREFIXES):
        cell.data_type = "s"
        warnings.add("text-prefix-escaped")


def _serialize_value(value: IndependentValue | None) -> str:
    if value is None:
        return ""
    if value.error is not None:
        return value.error
    if value.is_nan:
        return "NaN"
    return str(value.value)


def _make_temp_path(destination: Path) -> Path:
    try:
        descriptor, name = tempfile.mkstemp(
            prefix=f".{destination.stem}-",
            suffix=destination.suffix,
            dir=destination.parent,
        )
    except OSError as exc:
        raise ExecutionError(
            f"Could not create a temporary workbook next to {destination}",
            details={"destination": str(destination), "reason": str(exc)},
        ) from exc
    os.close(descriptor)
    return Path(name)


def _save_workbook(workbook: Workbook, destination: Path) -> None:
    try:
        workbook.save(destination)
    except PermissionError as exc:
        raise WorkbookLockedError(
            f"Workbook is locked or not writable: {destination}",
            details={"path": str(destination)},
        ) from exc
    except (OSError, ValueError, InvalidFileException, BadZipFile) as exc:
        raise ExecutionError(
            "The output workbook could not be saved",
            details={"path": str(destination), "reason": type(exc).__name__},
        ) from exc


def _verify_temp_workbook(
    path: Path,
    config: AppConfig,
    *,
    expected_macro_enabled: bool,
) -> None:
    """Reopen a staged workbook through archive safety before replacing it."""

    try:
        with open_workbook_source(path, config=config) as staged:
            if staged.is_macro_enabled is not expected_macro_enabled:
                raise ExecutionError(
                    "staged workbook changed format before replacement",
                    details={"path": str(path)},
                )
            if not staged.workbook_formulas.sheetnames:
                raise ExecutionError(
                    "staged workbook has no worksheets",
                    details={"path": str(path)},
                )
    except ExcelAssistantError:
        raise
    except (OSError, ValueError, UnicodeError) as exc:
        raise ExecutionError(
            "staged workbook could not be verified before replacement",
            details={"path": str(path), "reason": type(exc).__name__},
        ) from exc


def _atomic_replace(source: Path, destination: Path) -> None:
    try:
        os.replace(source, destination)
    except PermissionError as exc:
        raise WorkbookLockedError(
            f"Workbook is locked and cannot be replaced: {destination}",
            details={"path": str(destination)},
        ) from exc
    except OSError as exc:
        raise ExecutionError(
            f"The output workbook could not be atomically replaced: {destination}",
            details={
                "source": str(source),
                "destination": str(destination),
                "reason": str(exc),
            },
        ) from exc


def _discard_partial_backup(path: Path) -> None:
    try:
        path.unlink(missing_ok=True)
    except OSError:
        pass


def _create_backup(source: Path, *, label: str = "source workbook") -> Path:
    timestamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%S%fZ")
    candidate = source.with_name(f"{source.stem}{source.suffix}.{timestamp}.bak")
    counter = 1
    while True:
        try:
            reserved = os.open(
                candidate, os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o600
            )
        except FileExistsError:
            candidate = source.with_name(
                f"{source.stem}{source.suffix}.{timestamp}-{counter}.bak"
            )
            counter += 1
            continue
        except PermissionError as exc:
            raise WorkbookLockedError(
                f"Workbook is locked and cannot be backed up: {source}",
                details={"path": str(source), "backup_path": str(candidate)},
            ) from exc
        except OSError as exc:
            raise ExecutionError(
                f"The {label} could not be backed up",
                details={
                    "source": str(source),
                    "backup_path": str(candidate),
                    "reason": str(exc),
                },
            ) from exc
        try:
            os.close(reserved)
        except OSError as exc:
            _discard_partial_backup(candidate)
            raise ExecutionError(
                f"The {label} could not be backed up",
                details={
                    "source": str(source),
                    "backup_path": str(candidate),
                    "reason": str(exc),
                },
            ) from exc
        break
    try:
        shutil.copy2(source, candidate)
    except PermissionError as exc:
        _discard_partial_backup(candidate)
        raise WorkbookLockedError(
            f"Workbook is locked and cannot be backed up: {source}",
            details={"path": str(source), "backup_path": str(candidate)},
        ) from exc
    except OSError as exc:
        _discard_partial_backup(candidate)
        raise ExecutionError(
            f"The {label} could not be backed up",
            details={
                "source": str(source),
                "backup_path": str(candidate),
                "reason": str(exc),
            },
        ) from exc
    return candidate


__all__ = [
    "WriteOutcome",
    "resolve_output_path",
    "resolve_pivot_recipe_path",
    "write_execution_result",
]
