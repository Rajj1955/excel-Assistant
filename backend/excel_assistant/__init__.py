"""Excel Assistant backend package.

Importing this package must stay cheap and offline-safe. It must not import
spaCy, sentence-transformers, torch, or any other network-capable library;
those are loaded lazily by :mod:`excel_assistant.runtime.model_registry` only
when a pipeline stage actually needs them.

The offline environment defaults below are installed at import time and use
``setdefault``: an administrator running an explicit provisioning command can
override them for that process, while normal application processes stay
offline by default.
"""

from __future__ import annotations

import os
from typing import Final

__version__: Final[str] = "0.1.0"

OFFLINE_ENV_DEFAULTS: Final[dict[str, str]] = {
    "HF_HUB_OFFLINE": "1",
    "TRANSFORMERS_OFFLINE": "1",
    "HF_HUB_DISABLE_TELEMETRY": "1",
    "HF_HUB_DISABLE_IMPLICIT_TOKEN": "1",
    "TOKENIZERS_PARALLELISM": "false",
}


def _install_offline_defaults() -> None:
    for key, value in OFFLINE_ENV_DEFAULTS.items():
        os.environ.setdefault(key, value)


_install_offline_defaults()

__all__ = ["OFFLINE_ENV_DEFAULTS", "__version__"]
