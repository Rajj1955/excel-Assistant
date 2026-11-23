"""LLM provider interface.

LLM integration is disabled for this project. A provider can be supplied in a
future phase, but the default implementation is inert: it performs no network
access, imports no client library, and raises immediately if invoked.
"""

from __future__ import annotations

from collections.abc import Mapping
from typing import Any, NoReturn, Protocol, runtime_checkable

from excel_assistant.errors import LLMDisabledError


@runtime_checkable
class LLMProvider(Protocol):
    """Minimal provider contract (Phase 4+ only)."""

    name: str
    enabled: bool

    def is_available(self) -> bool: ...

    def complete(
        self, prompt: str, *, context: Mapping[str, Any] | None = None
    ) -> str: ...


class DisabledLLMProvider:
    """Inert default provider. Never performs I/O."""

    name = "disabled"
    enabled = False

    def is_available(self) -> bool:
        return False

    def complete(
        self, prompt: str, *, context: Mapping[str, Any] | None = None
    ) -> NoReturn:
        raise LLMDisabledError(
            "LLM integration is disabled; no external model calls are permitted",
            details={"provider": self.name},
        )
