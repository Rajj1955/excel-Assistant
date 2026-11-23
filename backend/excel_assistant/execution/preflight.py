"""Read-only workbook preflight scans.

These helpers inspect source artifacts before any write. Fidelity findings are
informational: they say which Excel features may not survive a save, but never
block or repair a workbook. Source-integrity reporting records formula cells
that have no cached value so downstream evaluation can keep them as unknown
instead of turning them into zero.
"""

from __future__ import annotations

import zipfile
from pathlib import Path

from excel_assistant.errors import (
    CorruptWorkbookError,
    UnsupportedWorkbookFormatError,
    WorkbookError,
    WorkbookNotFoundError,
)
from excel_assistant.schemas.execution import (
    FidelityFinding,
    FidelityReport,
    FidelityRisk,
    SourceFormulaCell,
    SourceIntegrityReport,
)
from excel_assistant.workbook.source import SUPPORTED_EXTENSIONS, WorkbookSource

_FIDELITY_MARKERS: tuple[tuple[FidelityRisk, tuple[str, ...], str], ...] = (
    (
        FidelityRisk.CHARTS,
        ("xl/charts/", "xl/chartsheets/"),
        "Charts may be reformatted or dropped when the workbook is rewritten.",
    ),
    (
        FidelityRisk.VBA,
        ("vbaproject.bin", "xl/vba/"),
        "VBA projects are not preserved by openpyxl; use an .xlsm-aware writer.",
    ),
    (
        FidelityRisk.PIVOT_CACHE,
        ("pivotcache", "pivottable"),
        "Native PivotTable caches and definitions may not survive a save.",
    ),
    (
        FidelityRisk.EXTERNAL_LINKS,
        ("externallinks/",),
        "External workbook links may be broken or stripped on rewrite.",
    ),
    (
        FidelityRisk.SIGNATURES,
        ("_xmlsignatures/", "xl/signatures/"),
        "Digital signatures are invalidated by any modification to the package.",
    ),
    (
        FidelityRisk.DRAWINGS,
        ("xl/drawings/",),
        "Drawing anchors and shapes may shift or be lost during rewriting.",
    ),
    (
        FidelityRisk.IMAGES,
        ("xl/media/",),
        "Embedded images may be re-encoded or dropped on save.",
    ),
    (
        FidelityRisk.SLICERS,
        ("slicer", "timeline"),
        "Slicers and timeline controls may not be preserved by a save.",
    ),
    (
        FidelityRisk.ACTIVEX,
        ("activex",),
        "ActiveX controls are not supported by the workbook writer.",
    ),
)


def _resolve_archive_path(path: str | Path) -> Path:
    raw = Path(path).expanduser()
    if not raw.exists():
        raise WorkbookNotFoundError(
            f"Workbook not found: {raw}",
            details={"path": str(raw)},
        )
    if not raw.is_file():
        raise WorkbookError(
            f"Workbook path is not a file: {raw}",
            details={"path": str(raw)},
        )
    if raw.suffix.lower() not in SUPPORTED_EXTENSIONS:
        raise UnsupportedWorkbookFormatError(
            f"Unsupported workbook format {raw.suffix or '(none)'}; only .xlsx "
            "and .xlsm packages can be scanned.",
            details={"path": str(raw), "extension": raw.suffix.lower()},
        )
    return raw


def scan_fidelity(path: str | Path) -> FidelityReport:
    """List workbook parts that may not survive a rewrite.

    The package is opened read-only; no part is extracted, repaired or written.
    """

    resolved = _resolve_archive_path(path)
    try:
        with zipfile.ZipFile(resolved) as archive:
            names = tuple(archive.namelist())
    except zipfile.BadZipFile as exc:
        raise CorruptWorkbookError(
            "The workbook is not a valid XLSX/XLSM package.",
            details={"path": str(resolved), "reason": "bad zip container"},
        ) from exc
    except PermissionError as exc:
        raise WorkbookError(
            f"Workbook cannot be read because access was denied: {resolved}",
            details={"path": str(resolved)},
        ) from exc
    except OSError as exc:
        raise WorkbookError(
            f"Workbook package could not be read: {resolved}",
            details={"path": str(resolved), "reason": str(exc)},
        ) from exc

    lowered = tuple(name.casefold() for name in names)
    findings: list[FidelityFinding] = []
    for risk, markers, impact in _FIDELITY_MARKERS:
        parts = tuple(
            sorted(
                name
                for name, name_lower in zip(names, lowered)
                if any(marker in name_lower for marker in markers)
            )
        )
        if parts:
            findings.append(FidelityFinding(risk=risk, parts=parts, impact=impact))
    return FidelityReport(path=str(path), findings=tuple(findings))


def scan_source_integrity(source: WorkbookSource) -> SourceIntegrityReport:
    """Compare formula-view cells with their cached-value-view counterparts."""

    uncached: list[SourceFormulaCell] = []
    cached_count = 0
    for worksheet in source.workbook_formulas.worksheets:
        try:
            values_sheet = source.workbook_values[worksheet.title]
        except KeyError as exc:
            raise WorkbookError(
                f"The cached-value view is missing worksheet {worksheet.title!r}.",
                details={"sheet": worksheet.title, "path": str(source.path)},
            ) from exc
        for row in worksheet.iter_rows():
            for cell in row:
                if cell.data_type != "f":
                    continue
                formula = cell.value
                if not isinstance(formula, str) or not formula:
                    continue
                cached_value = values_sheet.cell(row=cell.row, column=cell.column).value
                if cached_value is None:
                    uncached.append(
                        SourceFormulaCell(
                            sheet=worksheet.title,
                            cell=cell.coordinate,
                            formula=formula,
                        )
                    )
                else:
                    cached_count += 1

    return SourceIntegrityReport(
        path=str(source.path),
        uncached_formula_cells=tuple(uncached),
        cached_formula_cells=cached_count,
    )


__all__ = ["scan_fidelity", "scan_source_integrity"]
