"""Opt-in real Streamlit/Playwright smoke for the live business queries.

Set ``EXCEL_ASSISTANT_LIVE_BROWSER=1`` and
``EXCEL_ASSISTANT_SMOKE_WORKBOOK=/path/to/workbook.xlsx`` to run these tests.
They are skipped in the default suite because they need a browser binary and a
real workbook supplied by the caller.
"""

from __future__ import annotations

import hashlib
import os
import socket
import subprocess
import sys
import time
import urllib.request
from pathlib import Path

import pytest
from openpyxl import load_workbook

REPO_ROOT = Path(__file__).resolve().parents[3]
FRONTEND_APP = REPO_ROOT / "frontend" / "app.py"
WORKBOOK = Path(os.environ.get("EXCEL_ASSISTANT_SMOKE_WORKBOOK", ""))

pytestmark = [
    pytest.mark.integration,
    pytest.mark.skipif(
        os.environ.get("EXCEL_ASSISTANT_LIVE_BROWSER") != "1",
        reason="set EXCEL_ASSISTANT_LIVE_BROWSER=1 to run the live browser smoke",
    ),
    pytest.mark.skipif(
        not WORKBOOK.is_file(),
        reason="set EXCEL_ASSISTANT_SMOKE_WORKBOOK to a readable workbook",
    ),
]

_Q1 = "Calculate the average salary of employees in the IT department."
_Q2 = "Show employees in Bangalore sorted by salary in descending order."
_Q3 = "Calculate total revenue for Bangalore in January."
_Q4 = "Show the five employees with the highest salary."

_Q2_NAMES = [
    "Kabir Verma",
    "Aditya Roy",
    "Aarav Sharma",
    "Vivaan Joshi",
    "Ananya Rao",
]
_Q4_NAMES = [
    "Kabir Verma",
    "Aditya Roy",
    "Sara Khan",
    "Rohan Das",
    "Aarav Sharma",
]


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.bind(("127.0.0.1", 0))
        return int(sock.getsockname()[1])


def _wait_for_health(port: int) -> None:
    url = f"http://127.0.0.1:{port}/_stcore/health"
    deadline = time.monotonic() + 90
    last_error: Exception | None = None
    while time.monotonic() < deadline:
        try:
            with urllib.request.urlopen(url, timeout=2) as response:
                if response.status == 200 and response.read().strip() == b"ok":
                    return
        except Exception as exc:  # noqa: BLE001 - startup can fail transiently
            last_error = exc
        time.sleep(0.25)
    raise RuntimeError(f"Streamlit health check timed out: {last_error}")


@pytest.fixture(scope="module")
def streamlit_page():
    """Start a real Streamlit server and expose a Playwright page."""

    sync_playwright = pytest.importorskip("playwright.sync_api").sync_playwright
    port = _free_port()
    url = f"http://127.0.0.1:{port}"
    command = [
        sys.executable,
        "-m",
        "streamlit",
        "run",
        str(FRONTEND_APP),
        "--server.address",
        "127.0.0.1",
        "--server.port",
        str(port),
        "--server.headless",
        "true",
        "--browser.gatherUsageStats",
        "false",
    ]
    process = subprocess.Popen(
        command,
        cwd=REPO_ROOT / "backend",
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
    )
    try:
        _wait_for_health(port)
        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(headless=True)
            context = browser.new_context(
                viewport={"width": 1500, "height": 1100},
                accept_downloads=True,
            )
            page = context.new_page()
            console_errors: list[str] = []
            page_errors: list[str] = []
            page.on(
                "console",
                lambda message: console_errors.append(message.text)
                if message.type == "error"
                else None,
            )
            page.on("pageerror", lambda error: page_errors.append(str(error)))
            yield page, url, console_errors, page_errors
            browser.close()
    finally:
        process.terminate()
        try:
            process.wait(timeout=10)
        except subprocess.TimeoutExpired:
            process.kill()
            process.wait(timeout=10)


def _open(page, url: str) -> None:
    page.goto(url, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_selector("textarea", timeout=60000)


def _upload(page) -> None:
    page.locator('input[type="file"]').set_input_files(str(WORKBOOK))
    page.wait_for_function(
        "() => document.body.innerText.includes('KB')", timeout=60000
    )


def _run(page, query: str) -> None:
    page.locator("textarea").fill(query)
    page.get_by_role("button", name="Run query").click()
    page.get_by_text(f"Query: {query}", exact=True).wait_for(timeout=120000)
    page.get_by_text("Success:", exact=False).last.wait_for(timeout=120000)


def _wait_for_table(page, names: list[str]) -> None:
    page.wait_for_function(
        "(names) => names.every(name => "
        "document.querySelector('[data-testid=\"stDataFrame\"]')"
        "?.textContent.includes(name))",
        arg=names,
        timeout=120000,
    )


def _download(page):
    button = page.get_by_role("button", name="Download output workbook")
    button.wait_for(timeout=120000)
    with page.expect_download(timeout=60000) as download_info:
        button.click()
    return download_info.value


def _saved_download(download, target: Path) -> Path:
    """Playwright artifact paths lack an extension, so copy before reading."""

    download.save_as(target)
    return target


def _result_value(download, target: Path) -> str | None:
    workbook = load_workbook(_saved_download(download, target), data_only=True)
    try:
        return workbook["Assistant Results"].cell(row=2, column=10).value
    finally:
        workbook.close()


def _table_names(download, target: Path, count: int) -> list[object]:
    workbook = load_workbook(_saved_download(download, target), data_only=True)
    try:
        worksheet = workbook["Assistant Table"]
        return [worksheet.cell(row=row, column=1).value for row in range(2, count + 2)]
    finally:
        workbook.close()


def test_live_queries_are_visible_and_exported(streamlit_page, tmp_path: Path) -> None:
    page, url, console_errors, page_errors = streamlit_page
    original_hash = _sha256(WORKBOOK)
    _open(page, url)
    _upload(page)

    _run(page, _Q1)
    page.get_by_text("72,800", exact=True).wait_for(timeout=120000)
    assert _result_value(_download(page), tmp_path / "q1.xlsx") == "72800.0"

    _run(page, _Q2)
    _wait_for_table(page, _Q2_NAMES)
    assert _table_names(
        _download(page), tmp_path / "q2.xlsx", len(_Q2_NAMES)
    ) == _Q2_NAMES

    _run(page, _Q3)
    page.get_by_text("197,000", exact=True).wait_for(timeout=120000)
    assert _result_value(_download(page), tmp_path / "q3.xlsx") == "197000.0"

    _run(page, _Q4)
    _wait_for_table(page, _Q4_NAMES)
    assert _table_names(
        _download(page), tmp_path / "q4.xlsx", len(_Q4_NAMES)
    ) == _Q4_NAMES

    assert console_errors == []
    assert page_errors == []
    assert _sha256(WORKBOOK) == original_hash


def test_cleared_upload_does_not_run_a_query(streamlit_page) -> None:
    page, url, console_errors, page_errors = streamlit_page
    _open(page, url)
    _upload(page)

    page.locator('[data-testid="stFileChipDeleteBtn"] button').click()
    page.wait_for_function(
        "() => !document.body.innerText.includes('KB')", timeout=60000
    )
    page.locator("textarea").fill("sum salary")
    page.get_by_role("button", name="Run query").click()
    page.get_by_text("Upload an .xlsx or .xlsm workbook first.").wait_for(
        timeout=60000
    )

    assert page.get_by_role("button", name="Download output workbook").count() == 0
    assert console_errors == []
    assert page_errors == []


def test_download_cancellation_is_reported(streamlit_page) -> None:
    page, url, console_errors, page_errors = streamlit_page
    _open(page, url)
    _upload(page)
    _run(page, _Q1)

    download = _download(page)
    download.cancel()

    assert download.failure() is not None
    assert console_errors == []
    assert page_errors == []
