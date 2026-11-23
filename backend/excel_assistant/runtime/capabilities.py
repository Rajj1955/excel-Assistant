"""Runtime capability detection.

Capabilities are probed without importing heavyweight libraries, so ``doctor``
and the confidence gate can reason about which pipeline layers are usable
without paying model-loading costs or triggering any network access.
"""

from __future__ import annotations

import importlib.util
import os
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from excel_assistant.config import AppConfig


@dataclass(frozen=True)
class ComponentCapability:
    name: str
    available: bool
    detail: str
    required: bool = False


@dataclass(frozen=True)
class CapabilityReport:
    components: tuple[ComponentCapability, ...]
    offline: bool
    phase: int

    def get(self, name: str) -> ComponentCapability | None:
        for component in self.components:
            if component.name == name:
                return component
        return None

    def is_available(self, name: str) -> bool:
        component = self.get(name)
        return bool(component and component.available)

    def missing_required(self) -> tuple[str, ...]:
        return tuple(
            component.name
            for component in self.components
            if component.required and not component.available
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "phase": self.phase,
            "offline": self.offline,
            "components": [
                {
                    "name": component.name,
                    "available": component.available,
                    "detail": component.detail,
                    "required": component.required,
                }
                for component in self.components
            ],
            "missing_required": list(self.missing_required()),
        }


def module_available(module: str) -> bool:
    """Return True when a module can be imported without importing it."""

    try:
        return importlib.util.find_spec(module) is not None
    except (ImportError, ValueError):
        return False


def hf_cache_dir() -> Path:
    explicit = os.environ.get("HF_HUB_CACHE")
    if explicit:
        return Path(explicit).expanduser()
    hf_home = os.environ.get("HF_HOME")
    base = (
        Path(hf_home).expanduser()
        if hf_home
        else Path.home() / ".cache" / "huggingface"
    )
    return base / "hub"


def sentence_transformer_cached(
    model_name: str, cache_dir: Path | None = None
) -> bool:
    """Check for a *complete* snapshot in the Hugging Face hub cache.

    A bare ``models--org--name`` directory can be left behind by an aborted
    download and must not be reported as usable, so at least one snapshot must
    contain the model configuration file.
    """

    folder = "models--" + model_name.replace("/", "--")
    root = cache_dir or hf_cache_dir()
    snapshots = root / folder / "snapshots"
    if not snapshots.is_dir():
        return False
    return any(
        (snapshot / "config.json").is_file()
        for snapshot in snapshots.iterdir()
        if snapshot.is_dir()
    )


def _distribution_version(module: str) -> str:
    """Read an installed distribution version without importing the module.

    Importing pandas/spaCy/torch merely to print a version would defeat the
    point of a lightweight capability probe, so package metadata is used.
    """

    try:
        from importlib.metadata import PackageNotFoundError, version
    except ImportError:  # pragma: no cover - Python 3.12 always has it
        return "unknown"

    for candidate in _DISTRIBUTION_NAMES.get(module, (module,)):
        try:
            return version(candidate)
        except PackageNotFoundError:
            continue
    return "installed (version unknown)"


_DISTRIBUTION_NAMES: dict[str, tuple[str, ...]] = {
    "sklearn": ("scikit-learn",),
    "sentence_transformers": ("sentence-transformers",),
    "openpyxl": ("openpyxl",),
}


def detect_capabilities(config: AppConfig) -> CapabilityReport:
    """Probe installed libraries and locally provisioned models."""

    components: list[ComponentCapability] = [
        ComponentCapability(
            name="python",
            available=sys.version_info >= (3, 12),
            detail=sys.version.split()[0],
            required=True,
        )
    ]

    for module, name in (
        ("pandas", "pandas"),
        ("numpy", "numpy"),
        ("openpyxl", "openpyxl"),
        ("sklearn", "scikit-learn"),
        ("pydantic", "pydantic"),
        ("joblib", "joblib"),
    ):
        available = module_available(module)
        components.append(
            ComponentCapability(
                name=name,
                available=available,
                detail=_distribution_version(module) if available else "not installed",
                required=True,
            )
        )

    spacy_available = module_available("spacy")
    components.append(
        ComponentCapability(
            name="spacy",
            available=spacy_available,
            detail=_distribution_version("spacy") if spacy_available else "not installed",
            required=False,
        )
    )

    spacy_model = config.models.spacy_model
    spacy_model_available = module_available(spacy_model)
    components.append(
        ComponentCapability(
            name="spacy-model",
            available=spacy_model_available,
            detail=(
                spacy_model if spacy_model_available else f"{spacy_model} not installed"
            ),
            required=False,
        )
    )

    st_library = module_available("sentence_transformers")
    components.append(
        ComponentCapability(
            name="sentence-transformers",
            available=st_library,
            detail=(
                _distribution_version("sentence_transformers")
                if st_library
                else "not installed"
            ),
            required=False,
        )
    )

    st_model = config.models.sentence_transformer_model
    st_model_cached = sentence_transformer_cached(st_model)
    components.append(
        ComponentCapability(
            name="sentence-transformer-model",
            available=st_model_cached,
            detail=(
                st_model
                if st_model_cached
                else f"{st_model} not present in local cache"
            ),
            required=False,
        )
    )

    rapidfuzz_available = module_available("rapidfuzz")
    components.append(
        ComponentCapability(
            name="rapidfuzz",
            available=rapidfuzz_available,
            detail=_distribution_version("rapidfuzz") if rapidfuzz_available else "not installed",
            required=False,
        )
    )

    streamlit_available = module_available("streamlit")
    components.append(
        ComponentCapability(
            name="streamlit",
            available=streamlit_available,
            detail=_distribution_version("streamlit") if streamlit_available else "not installed",
            required=False,
        )
    )

    return CapabilityReport(
        components=tuple(components),
        offline=os.environ.get("HF_HUB_OFFLINE") == "1",
        phase=config.phase.current_phase,
    )
