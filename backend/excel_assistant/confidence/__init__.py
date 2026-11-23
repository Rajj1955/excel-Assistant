"""Step 5 confidence orchestration.

Rules remain the highest-priority path. The semantic model is a calibrated,
advisory fallback used only when rules do not resolve a query; it never writes
workbooks, invents parameters or overrides phase gating.

Importing this package is cheap and offline-safe: heavy machine-learning
libraries are imported only when a semantic model is actually loaded.
"""

from __future__ import annotations

from excel_assistant.confidence.artifacts import (
    calibration_path,
    load_calibration_bundle,
    verify_profile,
    write_calibration_bundle,
)
from excel_assistant.confidence.calibration import (
    band_probe_stats,
    build_calibration_profile,
    fit_temperature,
    multiclass_brier,
    reliability_metrics,
    temperature_probabilities,
)
from excel_assistant.confidence.loader import SemanticFallback
from excel_assistant.confidence.orchestrator import (
    ConfidenceOrchestrator,
    SemanticPredictor,
    orchestrate_query,
)
from excel_assistant.confidence.responses import to_assistant_response

__all__ = [
    "ConfidenceOrchestrator",
    "SemanticFallback",
    "SemanticPredictor",
    "band_probe_stats",
    "build_calibration_profile",
    "calibration_path",
    "fit_temperature",
    "load_calibration_bundle",
    "multiclass_brier",
    "orchestrate_query",
    "reliability_metrics",
    "temperature_probabilities",
    "to_assistant_response",
    "verify_profile",
    "write_calibration_bundle",
]
