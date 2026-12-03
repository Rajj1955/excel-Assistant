"""Integration coverage for the frontend's CP5 resume contract."""

from __future__ import annotations

import hashlib
from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook

import sys

REPO_ROOT = Path(__file__).resolve().parents[3]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

import frontend.service as service
from excel_assistant.config import AppConfig, OrchestrationConfig
from excel_assistant.enums import WritePolicy
from excel_assistant.schemas.api import ResponseStatus

pytestmark = pytest.mark.integration

_P1_QUERY = "do not sum salary"
_P2_QUERY = "sum salary"


def _workbook(tmp_path: Path) -> Path:
    path = tmp_path / "book.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Employees"
    sheet.append(["salary", "region"])
    sheet.append([100, "West"])
    sheet.append([70, "East"])
    sheet.append([50, "West"])
    workbook.save(path)
    workbook.close()
    return path


def _config(base: AppConfig, *, threshold: float | None = None) -> AppConfig:
    update: dict[str, Any] = {
        "orchestration": OrchestrationConfig(semantic_enabled=False)
    }
    if threshold is not None:
        update["confidence"] = base.confidence.model_copy(
            update={"intent_threshold": threshold}
        )
    return base.model_copy(update=update)


def _initial(
    query: str,
    source: Path,
    config: AppConfig,
    store: Any,
    binding_id: str,
) -> Any:
    return service.run_assistant(
        query,
        source,
        write_policy=WritePolicy.COPY_ONLY,
        session_id="streamlit-1",
        config=config,
        resume_store=store,
        binding_id=binding_id,
    )


def _resume(
    query: str,
    source: Path,
    config: AppConfig,
    store: Any,
    descriptor: Any,
    value: str,
    *,
    binding_id: str | None = None,
) -> Any:
    answer = service.build_clarification_answer(descriptor, value)
    return service.run_assistant(
        query,
        source,
        write_policy=WritePolicy.COPY_ONLY,
        session_id="streamlit-1",
        config=config,
        clarification_answer=answer,
        resume_store=store,
        binding_id=descriptor.binding_id if binding_id is None else binding_id,
    )


def test_service_p1_resume_reaches_committed_outcome(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)
    before = hashlib.sha256(source.read_bytes()).hexdigest()
    active_config = _config(config)
    store = service.new_resume_store()
    binding_id = "upload-p1"

    initial = _initial(_P1_QUERY, source, active_config, store, binding_id)
    descriptor = service.resume_descriptor(initial)
    assert initial.status is ResponseStatus.CLARIFICATION_REQUIRED
    assert descriptor is not None
    assert [reply.value for reply in initial.quick_replies] == ["confirm", "cancel"]
    assert service.commit_status(initial) == "not_committed"

    resumed = _resume(
        _P1_QUERY, source, active_config, store, descriptor, "confirm"
    )
    assert resumed.status is ResponseStatus.OK
    assert service.commit_status(resumed) == "committed"
    assert resumed.data["execution"]["value"]["value"] == 220.0
    assert "token" not in service.safe_response_json(resumed)
    assert hashlib.sha256(source.read_bytes()).hexdigest() == before


def test_service_p2_resume_reaches_committed_outcome(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)
    active_config = _config(config, threshold=0.99)
    store = service.new_resume_store()

    initial = _initial(_P2_QUERY, source, active_config, store, "upload-p2")
    descriptor = service.resume_descriptor(initial)
    assert descriptor is not None
    assert "aggregate" in {reply.value for reply in initial.quick_replies}

    resumed = _resume(
        _P2_QUERY, source, active_config, store, descriptor, "aggregate"
    )
    assert resumed.status is ResponseStatus.OK
    assert service.commit_status(resumed) == "committed"
    assert resumed.data["context"]["resume"]["waived_warning"] is False


def test_service_rejects_stale_binding_replay_and_malformed_answers(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)
    active_config = _config(config)
    store = service.new_resume_store()
    initial = _initial(_P1_QUERY, source, active_config, store, "upload-stale")
    descriptor = service.resume_descriptor(initial)
    assert descriptor is not None

    stale = _resume(
        _P1_QUERY,
        source,
        active_config,
        store,
        descriptor,
        "confirm",
        binding_id="upload-other",
    )
    assert stale.status is ResponseStatus.ERROR
    assert stale.error is not None
    assert stale.error.code == "resume_token_error"

    ok = _resume(_P1_QUERY, source, active_config, store, descriptor, "confirm")
    assert ok.status is ResponseStatus.OK

    replay = _resume(_P1_QUERY, source, active_config, store, descriptor, "confirm")
    assert replay.status is ResponseStatus.ERROR
    assert replay.error is not None
    assert replay.error.code == "resume_token_error"
    replay_json = service.safe_response_json(replay)
    assert descriptor.token not in replay_json
    assert '"token": "[redacted]"' not in replay_json

    with pytest.raises(service.FrontendError):
        service.build_clarification_answer(descriptor, "")
