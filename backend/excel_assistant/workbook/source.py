"""Safe workbook opening, format validation and content hashing.

This module is the only place that opens a user workbook for schema
extraction. It deliberately opens the file twice: once with formulas and once
with cached values. The formula workbook provides merged-cell geometry and
formula detection; the values workbook provides the cached results that
``data_only=True`` can expose. Neither workbook is written to.
"""

from __future__ import annotations

import hashlib
import zipfile
from collections.abc import Iterator
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
from xml.etree.ElementTree import ParseError

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.workbook.workbook import Workbook

from excel_assistant.errors import (
    CorruptWorkbookError,
    PasswordProtectedWorkbookError,
    UnsupportedWorkbookFormatError,
    WorkbookError,
    WorkbookLockedError,
    WorkbookNotFoundError,
    WorkbookStructureError,
)

SUPPORTED_EXTENSIONS = frozenset({".xlsx", ".xlsm"})
_OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_REQUIRED_ZIP_PARTS = frozenset({"[Content_Types].xml", "xl/workbook.xml"})
_HASH_CHUNK_SIZE = 1024 * 1024


@dataclass(frozen=True)
class WorkbookSource:
    """An opened workbook, its identity and both openpyxl views of it."""

    path: Path
    sha256: str
    size_bytes: int
    extension: str
    is_macro_enabled: bool
    workbook_formulas: Workbook
    workbook_values: Workbook

    @property
    def workbook_id(self) -> str:
        """Content-derived identity; stable across renames of identical bytes."""

        return f"wb_{self.sha256[:32]}"


def _resolve_path(path: str | Path) -> Path:
    raw = Path(path).expanduser()
    if not raw.exists():
        raise WorkbookNotFoundError(
            f"Workbook not found: {raw}",
            details={"path": str(raw)},
        )
    resolved = raw.resolve()
    if not resolved.is_file():
        raise WorkbookError(
            f"Workbook path is not a file: {resolved}",
            details={"path": str(resolved)},
        )
    return resolved


def _validate_extension(path: Path) -> str:
    extension = path.suffix.lower()
    if extension == ".xls":
        raise UnsupportedWorkbookFormatError(
            "Legacy .xls workbooks are not supported; save the file as .xlsx "
            "or .xlsm first.",
            details={
                "path": str(path),
                "extension": extension,
                "supported": sorted(SUPPORTED_EXTENSIONS),
            },
        )
    if extension not in SUPPORTED_EXTENSIONS:
        raise UnsupportedWorkbookFormatError(
            f"Unsupported workbook format {extension or '(none)'}; only .xlsx "
            "and .xlsm are supported.",
            details={
                "path": str(path),
                "extension": extension,
                "supported": sorted(SUPPORTED_EXTENSIONS),
            },
        )
    return extension


def _hash_file(path: Path) -> tuple[str, int]:
    digest = hashlib.sha256()
    size = 0
    try:
        with path.open("rb") as handle:
            for chunk in iter(lambda: handle.read(_HASH_CHUNK_SIZE), b""):
                digest.update(chunk)
                size += len(chunk)
    except PermissionError as exc:
        raise WorkbookLockedError(
            f"Workbook cannot be read because access was denied: {path}",
            details={"path": str(path)},
        ) from exc
    except OSError as exc:
        raise WorkbookError(
            f"Workbook could not be read: {path}",
            details={"path": str(path), "reason": str(exc)},
        ) from exc
    return digest.hexdigest(), size


def _validate_container(path: Path) -> None:
    try:
        with path.open("rb") as handle:
            header = handle.read(8)
    except PermissionError as exc:
        raise WorkbookLockedError(
            f"Workbook cannot be read because access was denied: {path}",
            details={"path": str(path)},
        ) from exc
    except OSError as exc:
        raise WorkbookError(
            f"Workbook could not be read: {path}",
            details={"path": str(path), "reason": str(exc)},
        ) from exc

    if header.startswith(_OLE2_MAGIC):
        raise PasswordProtectedWorkbookError(
            "The workbook is encrypted or password-protected. Remove the "
            "password in Excel and save an unprotected copy before loading it.",
            details={"path": str(path)},
        )

    try:
        with zipfile.ZipFile(path) as archive:
            names = set(archive.namelist())
    except zipfile.BadZipFile as exc:
        raise CorruptWorkbookError(
            "The workbook is not a valid XLSX/XLSM package.",
            details={"path": str(path), "reason": "bad zip container"},
        ) from exc
    except PermissionError as exc:
        raise WorkbookLockedError(
            f"Workbook cannot be read because access was denied: {path}",
            details={"path": str(path)},
        ) from exc
    except OSError as exc:
        raise CorruptWorkbookError(
            "The workbook package could not be read.",
            details={"path": str(path), "reason": str(exc)},
        ) from exc

    missing = sorted(_REQUIRED_ZIP_PARTS - names)
    if missing:
        raise CorruptWorkbookError(
            "The workbook package is missing required Excel parts.",
            details={"path": str(path), "missing_parts": missing},
        )


def _load(
    path: Path,
    *,
    data_only: bool,
) -> Workbook:
    try:
        return load_workbook(
            filename=path,
            read_only=False,
            data_only=data_only,
            # The VBA blob is only needed when rewriting an .xlsm. Schema
            # extraction is read-only, so it is intentionally not loaded.
            keep_vba=False,
            keep_links=False,
        )
    except PermissionError as exc:
        raise WorkbookLockedError(
            f"Workbook cannot be read because access was denied: {path}",
            details={"path": str(path)},
        ) from exc
    except (InvalidFileException, zipfile.BadZipFile, KeyError, ValueError, ParseError) as exc:
        raise CorruptWorkbookError(
            "The workbook could not be parsed as an Excel file.",
            details={"path": str(path), "reason": type(exc).__name__},
        ) from exc
    except AttributeError as exc:
        # openpyxl 3.1.x can fail while reading a chart sheet with no drawing
        # relationship. Surface this as a typed structural limitation instead
        # of letting an unexpected library AttributeError escape.
        raise WorkbookStructureError(
            "The workbook contains a chart sheet or drawing structure that "
            "openpyxl cannot read. Re-save the workbook without the chart "
            "sheet or with a chart attached, then try again.",
            details={"path": str(path), "reason": str(exc)},
        ) from exc
    except OSError as exc:
        raise WorkbookError(
            f"Workbook could not be opened: {path}",
            details={"path": str(path), "reason": str(exc)},
        ) from exc


@contextmanager
def open_workbook_source(path: str | Path) -> Iterator[WorkbookSource]:
    """Open a supported workbook and guarantee both handles are closed."""

    resolved = _resolve_path(path)
    extension = _validate_extension(resolved)
    digest, size = _hash_file(resolved)
    if size == 0:
        raise CorruptWorkbookError(
            "The workbook file is empty.",
            details={"path": str(resolved), "size_bytes": 0},
        )
    _validate_container(resolved)

    is_macro_enabled = extension == ".xlsm"
    formulas = _load(
        resolved,
        data_only=False,
    )
    values: Workbook | None = None
    try:
        values = _load(
            resolved,
            data_only=True,
        )
        yield WorkbookSource(
            path=resolved,
            sha256=digest,
            size_bytes=size,
            extension=extension,
            is_macro_enabled=is_macro_enabled,
            workbook_formulas=formulas,
            workbook_values=values,
        )
    finally:
        if values is not None:
            values.close()
        formulas.close()
