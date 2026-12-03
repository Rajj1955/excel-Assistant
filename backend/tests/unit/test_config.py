"""Configuration and environment-override tests."""

from __future__ import annotations

import pytest
from pydantic import ValidationError

from excel_assistant.config import (
    ConfidenceConfig,
    PhaseConfig,
    WorkbookArchiveConfig,
    WriteConfig,
    load_config,
)
from excel_assistant.enums import OutputCollisionPolicy, WritePolicy
from excel_assistant.errors import ConfigurationError

pytestmark = pytest.mark.unit


def test_default_thresholds() -> None:
    config = load_config()
    assert config.confidence.intent_threshold == 0.80
    assert config.confidence.intent_top_two_gap == 0.10
    assert config.confidence.rule_short_circuit == 0.95
    assert config.confidence.entity_threshold == 0.85
    assert config.confidence.schema_validity_required is True
    assert config.phase.current_phase == 1
    assert config.write.default_policy is WritePolicy.COPY_ONLY
    assert config.write.results_sheet_name == "Assistant Results"


def test_paths_resolve_to_backend_data() -> None:
    config = load_config()
    assert config.paths.data_dir.name == "data"
    assert config.paths.excel_functions_file.exists()
    assert config.paths.models_dir.name == "models"
    assert config.paths.reports_dir.name == "reports"


def test_threshold_env_overrides(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_INTENT_THRESHOLD", "0.72")
    monkeypatch.setenv("EXCEL_ASSISTANT_INTENT_GAP", "0.20")
    monkeypatch.setenv("EXCEL_ASSISTANT_PHASE", "2")
    monkeypatch.setenv("EXCEL_ASSISTANT_WRITE_POLICY", "in_place_with_backup")

    config = load_config()
    assert config.confidence.intent_threshold == pytest.approx(0.72)
    assert config.confidence.intent_top_two_gap == pytest.approx(0.20)
    assert config.phase.current_phase == 2
    assert config.write.default_policy is WritePolicy.IN_PLACE_WITH_BACKUP


def test_invalid_numeric_env_raises(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_INTENT_THRESHOLD", "not-a-number")
    with pytest.raises(ConfigurationError):
        load_config()


def test_invalid_enum_env_raises(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_WRITE_POLICY", "banana")
    with pytest.raises(ConfigurationError):
        load_config()


def test_short_circuit_must_not_be_below_intent_threshold() -> None:
    with pytest.raises(ValidationError):
        ConfidenceConfig(intent_threshold=0.99, rule_short_circuit=0.80)


def test_phase_bounds() -> None:
    with pytest.raises(ValidationError):
        PhaseConfig(current_phase=0)
    with pytest.raises(ValidationError):
        PhaseConfig(current_phase=5)


def test_default_archive_and_collision_bounds() -> None:
    config = load_config()
    assert config.workbook.max_file_bytes == 256 * 1024 * 1024
    assert config.workbook.max_zip_entries == 5_000
    assert config.workbook.max_uncompressed_bytes == 100 * 1024 * 1024
    assert config.workbook.max_zip_compression_ratio == 500.0
    assert config.write.output_collision_policy is OutputCollisionPolicy.BACKUP


def test_archive_and_collision_env_overrides(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("EXCEL_ASSISTANT_ZIP_MAX_FILE_BYTES", "8192")
    monkeypatch.setenv("EXCEL_ASSISTANT_ZIP_MAX_ENTRIES", "25")
    monkeypatch.setenv("EXCEL_ASSISTANT_ZIP_MAX_UNCOMPRESSED_BYTES", "4096")
    monkeypatch.setenv("EXCEL_ASSISTANT_ZIP_MAX_COMPRESSION_RATIO", "12.5")
    monkeypatch.setenv("EXCEL_ASSISTANT_OUTPUT_COLLISION_POLICY", "reject")

    config = load_config()
    assert config.workbook.max_file_bytes == 8192
    assert config.workbook.max_zip_entries == 25
    assert config.workbook.max_uncompressed_bytes == 4096
    assert config.workbook.max_zip_compression_ratio == 12.5
    assert config.write.output_collision_policy is OutputCollisionPolicy.REJECT


def test_non_finite_compression_ratio_is_rejected() -> None:
    with pytest.raises(ValidationError):
        WorkbookArchiveConfig(max_zip_compression_ratio=float("nan"))
    with pytest.raises(ValidationError):
        WorkbookArchiveConfig(max_zip_compression_ratio=float("inf"))


@pytest.mark.parametrize(
    ("variable", "value"),
    [
        ("EXCEL_ASSISTANT_ZIP_MAX_FILE_BYTES", "0"),
        ("EXCEL_ASSISTANT_ZIP_MAX_ENTRIES", "0"),
        ("EXCEL_ASSISTANT_ZIP_MAX_COMPRESSION_RATIO", "nan"),
    ],
)
def test_invalid_archive_env_limits_raise_configuration_error(
    monkeypatch: pytest.MonkeyPatch, variable: str, value: str
) -> None:
    monkeypatch.setenv(variable, value)
    with pytest.raises(ConfigurationError, match="Workbook archive limits"):
        load_config()


@pytest.mark.parametrize(
    "overrides",
    [
        {"chart_sheet_name": "Assistant Results"},
        {"chart_sheet_name": "assistant results"},
        {"chart_sheet_name": "Assistant Table"},
        {"chart_sheet_name": "ASSISTANT TABLE"},
    ],
)
def test_chart_sheet_name_must_differ_from_other_helpers(overrides: dict[str, str]) -> None:
    with pytest.raises(ValidationError, match="must differ"):
        WriteConfig(**overrides)


def test_distinct_helper_sheet_names_are_accepted() -> None:
    write = WriteConfig(
        results_sheet_name="Results",
        table_sheet_name="Table",
        chart_sheet_name="Charts",
    )
    assert write.chart_sheet_name == "Charts"


def test_aliases_are_present() -> None:
    config = load_config()
    assert config.aliases["amt"] == "amount"
    assert config.aliases["qty"] == "quantity"
    assert config.aliases["avg"] == "average"
