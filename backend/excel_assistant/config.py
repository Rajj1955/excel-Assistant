"""Application configuration.

Every confidence threshold lives here (and can be overridden through
environment variables). No threshold is hard-coded anywhere else in the
package, which keeps the values tunable against the training/validation sets.
"""

from __future__ import annotations

import math
import os
import re
from enum import StrEnum
from pathlib import Path
from typing import Literal, TypeVar

from pydantic import BaseModel, ConfigDict, Field, ValidationError, model_validator

from excel_assistant.enums import (
    FormulaCompatibility,
    OutputCollisionPolicy,
    WritePolicy,
)
from excel_assistant.errors import ConfigurationError


def is_valid_pivot_recipe_suffix(suffix: str) -> bool:
    """Return whether ``suffix`` is a safe single-filename JSON sidecar suffix."""

    if not suffix.startswith(".") or not suffix.endswith(".json"):
        return False
    if len(suffix) <= len(".json"):
        return False
    if suffix != suffix.strip() or ".." in suffix:
        return False
    return re.search(r'[\\/:*?"<>|\x00-\x1f]', suffix) is None


#: Standard business abbreviations applied to *header names* during resolution.
#: They are never applied to free-form query text, so words such as "no"
#: keep their ordinary meaning inside a sentence.
DEFAULT_ALIASES: dict[str, str] = {
    "amt": "amount",
    "amounts": "amount",
    "qty": "quantity",
    "qnty": "quantity",
    "avg": "average",
    "av": "average",
    "cust": "customer",
    "custs": "customer",
    "num": "number",
    "dept": "department",
    "mgr": "manager",
    "emp": "employee",
    "emps": "employee",
    "sal": "salary",
    "rev": "revenue",
    "yr": "year",
    "mo": "month",
    "qtr": "quarter",
}


class OrchestrationConfig(BaseModel):
    """Step 5 confidence policy thresholds.

    These gate the *advisory* semantic fallback. They are intentionally
    stricter than the rules thresholds: the probe gap shows that a confidently
    classified paraphrase is still less reliable than a matching rule.
    """

    model_config = ConfigDict(frozen=True)

    semantic_enabled: bool = True
    semantic_model: Literal["tfidf", "embedding"] = "embedding"
    high_threshold: float = Field(default=0.90, ge=0.0, le=1.0)
    medium_threshold: float = Field(default=0.70, ge=0.0, le=1.0)
    reject_threshold: float = Field(default=0.40, ge=0.0, le=1.0)
    min_top_two_gap: float = Field(default=0.30, ge=0.0, le=1.0)
    calibration_file: str = Field(default="intent_calibration.json", min_length=1)

    @model_validator(mode="after")
    def _check_band_ordering(self) -> "OrchestrationConfig":
        if not self.reject_threshold < self.medium_threshold < self.high_threshold:
            raise ValueError(
                "thresholds must satisfy reject < medium < high"
            )
        return self


class QueryConfig(BaseModel):
    """Safe input bounds for natural-language queries."""

    model_config = ConfigDict(frozen=True)

    max_chars: int = Field(default=8_192, ge=1, le=100_000)
    max_parse_depth: int = Field(default=250, ge=1, le=1_000)


class ConfidenceConfig(BaseModel):
    """Independent confidence dimensions and their gates."""

    model_config = ConfigDict(frozen=True)

    intent_threshold: float = Field(default=0.80, ge=0.0, le=1.0)
    intent_top_two_gap: float = Field(default=0.10, ge=0.0, le=1.0)
    rule_short_circuit: float = Field(default=0.95, ge=0.0, le=1.0)
    entity_threshold: float = Field(default=0.85, ge=0.0, le=1.0)
    ambiguity_gap: float = Field(default=0.10, ge=0.0, le=1.0)
    schema_validity_required: bool = True
    required_parameters_enforced: bool = True

    @model_validator(mode="after")
    def _check_ordering(self) -> "ConfidenceConfig":
        if self.rule_short_circuit < self.intent_threshold:
            raise ValueError(
                "rule_short_circuit must be greater than or equal to intent_threshold"
            )
        return self


class PhaseConfig(BaseModel):
    """CAPABILITIES ARE ENABLED PER PHASE; future vulnerability is prevented."""

    model_config = ConfigDict(frozen=True)

    current_phase: int = Field(default=1, ge=1, le=4)
    pivot_cell_cap: int = Field(default=50_000, ge=1)


class WorkbookArchiveConfig(BaseModel):
    """Bounded ZIP inspection limits applied before workbook parsing."""

    model_config = ConfigDict(frozen=True)

    max_file_bytes: int = Field(
        default=256 * 1024 * 1024, ge=1, le=2 * 1024 * 1024 * 1024
    )
    max_zip_entries: int = Field(default=5_000, ge=1, le=100_000)
    max_uncompressed_bytes: int = Field(
        default=100 * 1024 * 1024, ge=1, le=2 * 1024 * 1024 * 1024
    )
    max_zip_compression_ratio: float = Field(default=500.0, gt=0.0, le=10_000.0)

    @model_validator(mode="after")
    def _check_finite_ratio(self) -> "WorkbookArchiveConfig":
        if not math.isfinite(self.max_zip_compression_ratio):
            raise ValueError("max_zip_compression_ratio must be finite")
        return self


class PlanningConfig(BaseModel):
    """Deterministic workbook-aware planning and field resolution settings."""

    model_config = ConfigDict(frozen=True)

    fuzzy_threshold: float = Field(default=0.86, ge=0.0, le=1.0)
    max_candidates: int = Field(default=5, ge=1, le=20)


class WriteConfig(BaseModel):
    """Workbook write policy defaults."""

    model_config = ConfigDict(frozen=True)

    default_policy: WritePolicy = WritePolicy.COPY_ONLY
    output_suffix: str = "_assistant"
    results_sheet_name: str = "Assistant Results"
    table_sheet_name: str = Field(default="Assistant Table", min_length=1)
    chart_sheet_name: str = Field(default="Assistant Charts", min_length=1)
    chart_anchor_cell: str = Field(default="E2", min_length=1)
    pivot_sheet_name: str = Field(default="Assistant Pivot", min_length=1)
    pivot_anchor_cell: str = Field(default="A1", min_length=1)
    pivot_recipe_suffix: str = Field(default=".pivot.json", min_length=5)
    create_backup_in_place: bool = True
    output_collision_policy: OutputCollisionPolicy = OutputCollisionPolicy.BACKUP

    @model_validator(mode="after")
    def _check_helper_settings(self) -> "WriteConfig":
        if len(self.chart_sheet_name) > 31 or re.search(r"[\\/*?:\[\]]", self.chart_sheet_name):
            raise ValueError("write.chart_sheet_name is not a valid Excel sheet name")
        if re.fullmatch(r"[A-Za-z]{1,3}[1-9][0-9]{0,6}", self.chart_anchor_cell) is None:
            raise ValueError("write.chart_anchor_cell must be a canonical A1 cell reference")
        existing_helpers = {
            self.results_sheet_name.strip().casefold(),
            self.table_sheet_name.strip().casefold(),
        }
        if self.chart_sheet_name.strip().casefold() in existing_helpers:
            raise ValueError(
                "write.chart_sheet_name must differ from write.results_sheet_name "
                "and write.table_sheet_name"
            )
        if len(self.pivot_sheet_name) > 31 or re.search(
            r"[\\/*?:\[\]]", self.pivot_sheet_name
        ):
            raise ValueError("write.pivot_sheet_name is not a valid Excel sheet name")
        if re.fullmatch(r"[A-Za-z]{1,3}[1-9][0-9]{0,6}", self.pivot_anchor_cell) is None:
            raise ValueError("write.pivot_anchor_cell must be a canonical A1 cell reference")
        reserved = {*existing_helpers, self.chart_sheet_name.strip().casefold()}
        if self.pivot_sheet_name.strip().casefold() in reserved:
            raise ValueError(
                "write.pivot_sheet_name must differ from write.results_sheet_name, "
                "write.table_sheet_name and write.chart_sheet_name"
            )
        if not is_valid_pivot_recipe_suffix(self.pivot_recipe_suffix):
            raise ValueError(
                "write.pivot_recipe_suffix must be a safe single-filename .json suffix"
            )
        return self


class FormulaConfig(BaseModel):
    """Formula generation settings."""

    model_config = ConfigDict(frozen=True)

    compatibility: FormulaCompatibility = FormulaCompatibility.MODERN
    max_nesting_depth: int = Field(default=8, ge=1, le=32)


class ValidationConfig(BaseModel):
    """Numeric tolerances for independent validation."""

    model_config = ConfigDict(frozen=True)

    numeric_rtol: float = Field(default=1e-6, gt=0.0)
    numeric_atol: float = Field(default=1e-9, gt=0.0)


class ModelConfig(BaseModel):
    """Locally provisioned model identifiers.

    Nothing here triggers a download: sentence-transformers models are loaded
    with ``local_files_only`` and spaCy models are loaded from local installs.
    """

    model_config = ConfigDict(frozen=True)

    spacy_model: str = "en_core_web_sm"
    sentence_transformer_model: str = "sentence-transformers/all-MiniLM-L6-v2"
    device: str = "cpu"
    local_files_only: bool = True


class TrainingConfig(BaseModel):
    """Offline training and evaluation settings.

    Hyperparameters live here so the artefact configuration hash is derived from
    one immutable object rather than scattered constants.
    """

    model_config = ConfigDict(frozen=True)

    seed: int = 42
    test_size: float = Field(default=0.20, gt=0.0, lt=0.5)
    cv_folds: int = Field(default=5, ge=2, le=10)
    tfidf_ngram_max: int = Field(default=2, ge=1, le=3)
    tfidf_min_df: int = Field(default=1, ge=1)
    tfidf_max_features: int = Field(default=20_000, ge=100)
    tfidf_char_ngram_min: int = Field(default=3, ge=1, le=6)
    tfidf_char_ngram_max: int = Field(default=5, ge=1, le=6)
    tfidf_char_max_features: int = Field(default=20_000, ge=100)
    logistic_c: float = Field(default=4.0, gt=0.0)
    logistic_max_iter: int = Field(default=2_000, ge=100)
    embedding_batch_size: int = Field(default=32, ge=1)
    dataset_file: str = "intent_training.jsonl"
    probe_file: str = "intent_probe.jsonl"
    tfidf_model_file: str = "intent_tfidf.joblib"
    embedding_model_file: str = "intent_embedding.joblib"

    @model_validator(mode="after")
    def _check_character_ngrams(self) -> "TrainingConfig":
        if self.tfidf_char_ngram_min > self.tfidf_char_ngram_max:
            raise ValueError(
                "tfidf_char_ngram_min must not exceed tfidf_char_ngram_max"
            )
        return self


class PathsConfig(BaseModel):
    """Filesystem layout rooted at the backend project directory."""

    model_config = ConfigDict(frozen=True, arbitrary_types_allowed=True)

    backend_root: Path

    @property
    def data_dir(self) -> Path:
        return self.backend_root / "data"

    @property
    def models_dir(self) -> Path:
        return self.backend_root / "models"

    @property
    def reports_dir(self) -> Path:
        return self.backend_root / "reports"

    @property
    def excel_functions_file(self) -> Path:
        return self.data_dir / "excel_functions.json"


class AppConfig(BaseModel):
    """Complete, immutable application configuration."""

    model_config = ConfigDict(frozen=True)

    query: QueryConfig = Field(default_factory=QueryConfig)
    confidence: ConfidenceConfig = Field(default_factory=ConfidenceConfig)
    orchestration: OrchestrationConfig = Field(default_factory=OrchestrationConfig)
    phase: PhaseConfig = Field(default_factory=PhaseConfig)
    workbook: WorkbookArchiveConfig = Field(default_factory=WorkbookArchiveConfig)
    planning: PlanningConfig = Field(default_factory=PlanningConfig)
    write: WriteConfig = Field(default_factory=WriteConfig)
    formula: FormulaConfig = Field(default_factory=FormulaConfig)
    validation: ValidationConfig = Field(default_factory=ValidationConfig)
    models: ModelConfig = Field(default_factory=ModelConfig)
    training: TrainingConfig = Field(default_factory=TrainingConfig)
    paths: PathsConfig
    aliases: dict[str, str] = Field(default_factory=lambda: dict(DEFAULT_ALIASES))


_EnumT = TypeVar("_EnumT", bound=StrEnum)


def _env(name: str) -> str | None:
    raw = os.environ.get(name)
    if raw is None:
        return None
    raw = raw.strip()
    return raw or None


def _float_env(name: str, default: float) -> float:
    raw = _env(name)
    if raw is None:
        return default
    try:
        return float(raw)
    except ValueError as exc:
        raise ConfigurationError(
            f"Environment variable {name} must be numeric, got {raw!r}",
            details={"variable": name, "value": raw},
        ) from exc


def _int_env(name: str, default: int) -> int:
    raw = _env(name)
    if raw is None:
        return default
    try:
        return int(raw)
    except ValueError as exc:
        raise ConfigurationError(
            f"Environment variable {name} must be an integer, got {raw!r}",
            details={"variable": name, "value": raw},
        ) from exc


def _enum_env(name: str, enum_type: type[_EnumT], default: _EnumT) -> _EnumT:
    raw = _env(name)
    if raw is None:
        return default
    try:
        return enum_type(raw.lower())
    except ValueError as exc:
        allowed = ", ".join(member.value for member in enum_type)
        raise ConfigurationError(
            f"Environment variable {name} must be one of: {allowed}",
            details={"variable": name, "value": raw},
        ) from exc


def _bool_env(name: str, default: bool) -> bool:
    raw = _env(name)
    if raw is None:
        return default
    lowered = raw.lower()
    if lowered in {"1", "true", "yes", "on"}:
        return True
    if lowered in {"0", "false", "no", "off"}:
        return False
    raise ConfigurationError(
        f"Environment variable {name} must be a boolean, got {raw!r}",
        details={"variable": name, "value": raw},
    )


def _choice_env(name: str, choices: tuple[str, ...], default: str) -> str:
    raw = _env(name)
    if raw is None:
        return default
    if raw.lower() not in choices:
        allowed = ", ".join(choices)
        raise ConfigurationError(
            f"Environment variable {name} must be one of: {allowed}",
            details={"variable": name, "value": raw},
        )
    return raw.lower()


def default_backend_root() -> Path:
    """Directory that holds ``excel_assistant/``, ``data/``, ``models/``."""

    return Path(__file__).resolve().parents[1]


def load_config(*, backend_root: Path | None = None) -> AppConfig:
    """Build the configuration, applying environment overrides.

    Recognised variables:

    ``EXCEL_ASSISTANT_BACKEND_ROOT``, ``EXCEL_ASSISTANT_PHASE``,
    ``EXCEL_ASSISTANT_QUERY_MAX_CHARS``,
    ``EXCEL_ASSISTANT_QUERY_MAX_PARSE_DEPTH``,
    ``EXCEL_ASSISTANT_ZIP_MAX_FILE_BYTES``,
    ``EXCEL_ASSISTANT_ZIP_MAX_ENTRIES``,
    ``EXCEL_ASSISTANT_ZIP_MAX_UNCOMPRESSED_BYTES``,
    ``EXCEL_ASSISTANT_ZIP_MAX_COMPRESSION_RATIO``,
    ``EXCEL_ASSISTANT_INTENT_THRESHOLD``, ``EXCEL_ASSISTANT_INTENT_GAP``,
    ``EXCEL_ASSISTANT_RULE_SHORTCIRCUIT``, ``EXCEL_ASSISTANT_ENTITY_THRESHOLD``,
    ``EXCEL_ASSISTANT_WRITE_POLICY``,
    ``EXCEL_ASSISTANT_OUTPUT_COLLISION_POLICY``,
    ``EXCEL_ASSISTANT_FORMULA_COMPAT``,
    ``EXCEL_ASSISTANT_PLANNING_FUZZY_THRESHOLD``,
    ``EXCEL_ASSISTANT_PLANNING_MAX_CANDIDATES``,
    ``EXCEL_ASSISTANT_SPACY_MODEL``, ``EXCEL_ASSISTANT_ST_MODEL``,
    ``EXCEL_ASSISTANT_ST_DEVICE``, ``EXCEL_ASSISTANT_TRAINING_SEED``,
    ``EXCEL_ASSISTANT_TRAINING_TEST_SIZE``,
    ``EXCEL_ASSISTANT_TRAINING_CV_FOLDS``,
    ``EXCEL_ASSISTANT_SEMANTIC_ENABLED``, ``EXCEL_ASSISTANT_SEMANTIC_MODEL``,
    ``EXCEL_ASSISTANT_CONFIDENCE_HIGH``, ``EXCEL_ASSISTANT_CONFIDENCE_MEDIUM``,
    ``EXCEL_ASSISTANT_CONFIDENCE_REJECT``, ``EXCEL_ASSISTANT_CONFIDENCE_GAP``.
    """

    env_root = _env("EXCEL_ASSISTANT_BACKEND_ROOT")
    root = (
        Path(env_root).expanduser()
        if env_root
        else (backend_root or default_backend_root())
    ).resolve()

    query = QueryConfig(
        max_chars=_int_env("EXCEL_ASSISTANT_QUERY_MAX_CHARS", 8_192),
        max_parse_depth=_int_env("EXCEL_ASSISTANT_QUERY_MAX_PARSE_DEPTH", 250),
    )
    confidence = ConfidenceConfig(
        intent_threshold=_float_env("EXCEL_ASSISTANT_INTENT_THRESHOLD", 0.80),
        intent_top_two_gap=_float_env("EXCEL_ASSISTANT_INTENT_GAP", 0.10),
        rule_short_circuit=_float_env("EXCEL_ASSISTANT_RULE_SHORTCIRCUIT", 0.95),
        entity_threshold=_float_env("EXCEL_ASSISTANT_ENTITY_THRESHOLD", 0.85),
    )
    orchestration = OrchestrationConfig(
        semantic_enabled=_bool_env("EXCEL_ASSISTANT_SEMANTIC_ENABLED", True),
        semantic_model=_choice_env(  # type: ignore[arg-type]
            "EXCEL_ASSISTANT_SEMANTIC_MODEL", ("tfidf", "embedding"), "embedding"
        ),
        high_threshold=_float_env("EXCEL_ASSISTANT_CONFIDENCE_HIGH", 0.90),
        medium_threshold=_float_env("EXCEL_ASSISTANT_CONFIDENCE_MEDIUM", 0.70),
        reject_threshold=_float_env("EXCEL_ASSISTANT_CONFIDENCE_REJECT", 0.40),
        min_top_two_gap=_float_env("EXCEL_ASSISTANT_CONFIDENCE_GAP", 0.30),
    )
    phase = PhaseConfig(current_phase=_int_env("EXCEL_ASSISTANT_PHASE", 1))
    try:
        workbook = WorkbookArchiveConfig(
            max_file_bytes=_int_env(
                "EXCEL_ASSISTANT_ZIP_MAX_FILE_BYTES", 256 * 1024 * 1024
            ),
            max_zip_entries=_int_env("EXCEL_ASSISTANT_ZIP_MAX_ENTRIES", 5_000),
            max_uncompressed_bytes=_int_env(
                "EXCEL_ASSISTANT_ZIP_MAX_UNCOMPRESSED_BYTES", 100 * 1024 * 1024
            ),
            max_zip_compression_ratio=_float_env(
                "EXCEL_ASSISTANT_ZIP_MAX_COMPRESSION_RATIO", 500.0
            ),
        )
    except ValidationError as exc:
        raise ConfigurationError(
            "Workbook archive limits are invalid",
            details={"reason": str(exc)},
        ) from exc
    planning = PlanningConfig(
        fuzzy_threshold=_float_env(
            "EXCEL_ASSISTANT_PLANNING_FUZZY_THRESHOLD", 0.86
        ),
        max_candidates=_int_env("EXCEL_ASSISTANT_PLANNING_MAX_CANDIDATES", 5),
    )
    write = WriteConfig(
        default_policy=_enum_env(
            "EXCEL_ASSISTANT_WRITE_POLICY", WritePolicy, WritePolicy.COPY_ONLY
        ),
        output_collision_policy=_enum_env(
            "EXCEL_ASSISTANT_OUTPUT_COLLISION_POLICY",
            OutputCollisionPolicy,
            OutputCollisionPolicy.BACKUP,
        ),
        chart_sheet_name=(
            _env("EXCEL_ASSISTANT_CHART_SHEET") or "Assistant Charts"
        ),
        chart_anchor_cell=(
            _env("EXCEL_ASSISTANT_CHART_ANCHOR") or "E2"
        ),
        pivot_sheet_name=(
            _env("EXCEL_ASSISTANT_PIVOT_SHEET") or "Assistant Pivot"
        ),
        pivot_anchor_cell=(
            _env("EXCEL_ASSISTANT_PIVOT_ANCHOR") or "A1"
        ),
        pivot_recipe_suffix=(
            _env("EXCEL_ASSISTANT_PIVOT_RECIPE_SUFFIX") or ".pivot.json"
        ),
    )
    formula = FormulaConfig(
        compatibility=_enum_env(
            "EXCEL_ASSISTANT_FORMULA_COMPAT",
            FormulaCompatibility,
            FormulaCompatibility.MODERN,
        )
    )
    models = ModelConfig(
        spacy_model=_env("EXCEL_ASSISTANT_SPACY_MODEL") or "en_core_web_sm",
        sentence_transformer_model=(
            _env("EXCEL_ASSISTANT_ST_MODEL")
            or "sentence-transformers/all-MiniLM-L6-v2"
        ),
        device=_env("EXCEL_ASSISTANT_ST_DEVICE") or "cpu",
    )
    training = TrainingConfig(
        seed=_int_env("EXCEL_ASSISTANT_TRAINING_SEED", 42),
        test_size=_float_env("EXCEL_ASSISTANT_TRAINING_TEST_SIZE", 0.20),
        cv_folds=_int_env("EXCEL_ASSISTANT_TRAINING_CV_FOLDS", 5),
    )

    return AppConfig(
        query=query,
        confidence=confidence,
        orchestration=orchestration,
        phase=phase,
        workbook=workbook,
        planning=planning,
        write=write,
        formula=formula,
        models=models,
        training=training,
        paths=PathsConfig(backend_root=root),
    )
