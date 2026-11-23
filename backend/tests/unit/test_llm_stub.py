"""LLM stub tests: the provider must stay inert."""

from __future__ import annotations

import pytest

from excel_assistant.errors import LLMDisabledError
from excel_assistant.llm.base import DisabledLLMProvider, LLMProvider

pytestmark = pytest.mark.unit


def test_disabled_provider_reports_unavailable() -> None:
    provider = DisabledLLMProvider()
    assert provider.enabled is False
    assert provider.is_available() is False


def test_disabled_provider_raises_on_use() -> None:
    provider = DisabledLLMProvider()
    with pytest.raises(LLMDisabledError):
        provider.complete("Summarise this workbook")


def test_disabled_provider_satisfies_protocol() -> None:
    assert isinstance(DisabledLLMProvider(), LLMProvider)
