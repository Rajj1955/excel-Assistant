"""Focused tests for read-only Step 7 workbook preflight scans."""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest
from openpyxl import Workbook

from excel_assistant.errors import (
    CorruptWorkbookError,
    UnsupportedWorkbookFormatError,
    WorkbookNotFoundError,
)
from excel_assistant.execution.preflight import scan_fidelity, scan_source_integrity
from excel_assistant.schemas.execution import FidelityRisk
from excel_assistant.workbook.source import WorkbookSource


@pytest.fixture
def plain_workbook(tmp_path: Path) -> Path:
    path = tmp_path / "plain.xlsx"
    workbook = Workbook()
    workbook.active["A1"] = "value"
    workbook.save(path)
    return path


def test_source_integrity_separates_uncached_and_cached_formulas(
    tmp_path: Path,
) -> None:
    formulas = Workbook()
    formula_sheet = formulas.active
    formula_sheet.title = "Data"
    formula_sheet["A1"] = "=1+1"
    formula_sheet["A2"] = "=2+2"
    formula_sheet["B1"] = "literal"

    values = Workbook()
    value_sheet = values.active
    value_sheet.title = "Data"
    value_sheet["A1"] = 2
    value_sheet["A2"] = None
    value_sheet["B1"] = "literal"

    source = WorkbookSource(
        path=tmp_path / "source.xlsx",
        sha256="a" * 64,
        size_bytes=100,
        extension=".xlsx",
        is_macro_enabled=False,
        workbook_formulas=formulas,
        workbook_values=values,
    )
    report = scan_source_integrity(source)

    assert report.has_uncached is True
    assert len(report.uncached_formula_cells) == 1
    assert report.uncached_formula_cells[0].sheet == "Data"
    assert report.uncached_formula_cells[0].cell == "A2"
    assert report.uncached_formula_cells[0].formula == "=2+2"
    assert report.cached_formula_cells == 1
    assert report.path == str(source.path)


def test_fidelity_reports_risky_parts(tmp_path: Path) -> None:
    path = tmp_path / "feature_rich.xlsx"
    workbook = Workbook()
    workbook.active["A1"] = "value"
    workbook.save(path)

    parts = (
        "xl/charts/chart1.xml",
        "xl/drawings/drawing1.xml",
        "xl/media/image1.png",
        "xl/pivotCache/pivotCacheDefinition1.xml",
        "xl/externalLinks/externalLink1.xml",
        "xl/vbaProject.bin",
        "_xmlsignatures/sig1.xml",
        "xl/slicers/slicer1.xml",
        "xl/activeX/activeX1.xml",
    )
    with zipfile.ZipFile(path, "a") as archive:
        for part in parts:
            archive.writestr(part, "<part/>")

    report = scan_fidelity(path)
    found = {finding.risk for finding in report.findings}

    assert found == set(FidelityRisk)
    assert report.has_risks is True
    assert report.path == str(path)
    assert "xl/vbaProject.bin" in next(
        finding.parts for finding in report.findings if finding.risk is FidelityRisk.VBA
    )


def test_fidelity_clean_workbook_has_no_findings(plain_workbook: Path) -> None:
    report = scan_fidelity(plain_workbook)
    assert report.findings == ()
    assert report.has_risks is False


def test_fidelity_invalid_inputs_are_typed(tmp_path: Path) -> None:
    with pytest.raises(WorkbookNotFoundError):
        scan_fidelity(tmp_path / "missing.xlsx")

    bad_zip = tmp_path / "bad.xlsx"
    bad_zip.write_text("not a zip", encoding="utf-8")
    with pytest.raises(CorruptWorkbookError):
        scan_fidelity(bad_zip)

    wrong_extension = tmp_path / "book.xls"
    wrong_extension.write_bytes(b"irrelevant")
    with pytest.raises(UnsupportedWorkbookFormatError):
        scan_fidelity(wrong_extension)
