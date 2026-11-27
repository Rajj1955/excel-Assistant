"""Offline and determinism guards for the rules-first NLU layer.

The rules layer must not touch the network, must not import ML libraries, and
must produce identical JSON across processes and hash seeds. These guards run
in subprocesses so they cannot be satisfied accidentally by modules imported by
other tests.
"""

from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path

import pytest

pytestmark = pytest.mark.architecture

BACKEND_ROOT = Path(__file__).resolve().parents[2]
OFFLINE_VARS = {
    "HF_HUB_OFFLINE",
    "TRANSFORMERS_OFFLINE",
    "HF_HUB_DISABLE_TELEMETRY",
    "HF_HUB_DISABLE_IMPLICIT_TOKEN",
    "TOKENIZERS_PARALLELISM",
}

QUERIES = [
    "show employees where department is IT excluding HR",
    "not (department is IT and salary > 50000)",
    "neither department is IT nor salary > 50000",
    "salary not between 10000 and 20000",
    "top 10 employees by salary descending",
    "sum salary sorted descending",
    "which columns are in the sheet 'Q1 Data'",
    "staff without a manager",
    "median salary",
    "create a bar chart of salary by department",
    "pivot table of salary by department",
    "inner join Orders with Customers on customer id select order id as order_id",
]


def run_python(
    code: str,
    *,
    extra_env: dict[str, str] | None = None,
) -> subprocess.CompletedProcess[str]:
    env = {key: value for key, value in os.environ.items() if key not in OFFLINE_VARS}
    env["PYTHONPATH"] = str(BACKEND_ROOT)
    env["PYTHONIOENCODING"] = "utf-8"
    if extra_env:
        env.update(extra_env)
    return subprocess.run(
        [sys.executable, "-c", code],
        cwd=BACKEND_ROOT,
        env=env,
        capture_output=True,
        text=True,
        timeout=180,
        check=False,
    )


def _dump_all_queries() -> str:
    return f"""
import json
from excel_assistant.nlu import interpret_query

queries = {QUERIES!r}
payload = [
    interpret_query(query).result.model_dump(mode="json")
    for query in queries
]
print(json.dumps(payload, sort_keys=True, separators=(",", ":")))
"""


def test_output_is_identical_across_hash_seeds() -> None:
    outputs: list[str] = []
    for seed in ("0", "1", "424242"):
        result = run_python(
            _dump_all_queries(),
            extra_env={"PYTHONHASHSEED": seed},
        )
        assert result.returncode == 0, result.stderr
        outputs.append(result.stdout.strip().splitlines()[-1])

    assert len(set(outputs)) == 1, "NLU JSON changed with PYTHONHASHSEED"


def test_repeated_serialization_is_byte_identical() -> None:
    from excel_assistant.nlu import interpret_query

    payloads = [
        json.dumps(
            [
                interpret_query(query).result.model_dump(mode="json")
                for query in QUERIES
            ],
            sort_keys=True,
            separators=(",", ":"),
        )
        for _ in range(5)
    ]

    assert len(set(payloads)) == 1


def test_nlu_runs_with_network_blocked_and_without_ml_imports() -> None:
    code = f"""
import json
import os
import socket
import sys

class NetworkBlocked(RuntimeError):
    pass

def blocked(*args, **kwargs):
    raise NetworkBlocked("network access attempted")

socket.socket.connect = blocked
socket.socket.connect_ex = blocked
socket.create_connection = blocked
socket.getaddrinfo = blocked

from excel_assistant.nlu import interpret_query

queries = {QUERIES!r}
intents = [interpret_query(query).result.intent.value for query in queries]
heavy = {{
    name: name in sys.modules
    for name in ("spacy", "sentence_transformers", "torch", "sklearn", "pandas")
}}
print(json.dumps({{
    "count": len(intents),
    "intents": intents,
    "heavy": heavy,
    "hf_offline": os.environ.get("HF_HUB_OFFLINE"),
    "transformers_offline": os.environ.get("TRANSFORMERS_OFFLINE"),
    "telemetry_off": os.environ.get("HF_HUB_DISABLE_TELEMETRY"),
}}))
"""

    result = run_python(code)
    assert result.returncode == 0, result.stderr
    payload = json.loads(result.stdout.strip().splitlines()[-1])

    assert payload["count"] == len(QUERIES)
    assert "filter_rows" in payload["intents"]
    assert "aggregate" in payload["intents"]
    assert "create_chart" in payload["intents"]
    assert payload["heavy"] == {
        "spacy": False,
        "sentence_transformers": False,
        "torch": False,
        "sklearn": False,
        "pandas": False,
    }
    assert payload["hf_offline"] == "1"
    assert payload["transformers_offline"] == "1"
    assert payload["telemetry_off"] == "1"
