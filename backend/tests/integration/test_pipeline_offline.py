"""Pipeline-level offline integration test.

The whole facade is exercised in a fresh process with every socket entry point
replaced before imports. A network attempt therefore fails loudly instead of
silently falling back to a remote service.
"""

from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path

import pytest

pytestmark = pytest.mark.integration

BACKEND_ROOT = Path(__file__).resolve().parents[2]
OFFLINE_VARS = {
    "HF_HUB_OFFLINE",
    "TRANSFORMERS_OFFLINE",
    "HF_HUB_DISABLE_TELEMETRY",
    "HF_HUB_DISABLE_IMPLICIT_TOKEN",
    "TOKENIZERS_PARALLELISM",
}


def test_complete_pipeline_never_uses_a_socket() -> None:
    code = """
import json
import os
import socket
import tempfile
from pathlib import Path


def blocked(*args, **kwargs):
    raise RuntimeError("network access attempted")


socket.socket.connect = blocked
socket.socket.connect_ex = blocked
socket.create_connection = blocked
socket.getaddrinfo = blocked
socket.gethostbyname = blocked

from openpyxl import Workbook
from excel_assistant.pipeline import run_query

with tempfile.TemporaryDirectory() as folder:
    path = Path(folder) / "book.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Employees"
    worksheet.append(["salary", "region"])
    worksheet.append([100, "West"])
    worksheet.append([50, "West"])
    workbook.save(path)
    workbook.close()
    response = run_query("sum salary where region is West", path, session_id="offline")
    payload = {
        "status": response.status.value,
        "value": response.data["execution"]["value"]["value"],
        "hf_offline": os.environ.get("HF_HUB_OFFLINE"),
        "transformers_offline": os.environ.get("TRANSFORMERS_OFFLINE"),
        "telemetry_off": os.environ.get("HF_HUB_DISABLE_TELEMETRY"),
    }
print(json.dumps(payload))
"""
    env = {key: value for key, value in os.environ.items() if key not in OFFLINE_VARS}
    env["PYTHONPATH"] = str(BACKEND_ROOT)
    env["PYTHONIOENCODING"] = "utf-8"
    env["EXCEL_ASSISTANT_SEMANTIC_ENABLED"] = "false"

    completed = subprocess.run(
        [sys.executable, "-B", "-c", code],
        cwd=BACKEND_ROOT,
        env=env,
        capture_output=True,
        text=True,
        timeout=180,
        check=False,
    )

    assert completed.returncode == 0, completed.stderr
    payload = json.loads(completed.stdout.strip().splitlines()[-1])
    assert payload["status"] == "ok"
    assert payload["value"] == 150.0
    assert payload["hf_offline"] == "1"
    assert payload["transformers_offline"] == "1"
    assert payload["telemetry_off"] == "1"
