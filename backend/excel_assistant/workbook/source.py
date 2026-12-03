"""Safe workbook opening, format validation and content hashing.

This module is the only place that opens a user workbook for schema
extraction. It deliberately opens the file twice: once with formulas and once
with cached values. The formula workbook provides merged-cell geometry and
formula detection; the values workbook provides the cached results that
``data_only=True`` can expose. Neither workbook is written to.
"""

from __future__ import annotations

import hashlib
import posixpath
import zipfile
import zlib
from collections.abc import Iterator
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
from xml.etree.ElementTree import ParseError

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.workbook.workbook import Workbook

from excel_assistant.config import AppConfig, load_config
from excel_assistant.errors import (
    CorruptWorkbookError,
    PasswordProtectedWorkbookError,
    UnsupportedWorkbookFormatError,
    WorkbookError,
    WorkbookLimitExceededError,
    WorkbookLockedError,
    WorkbookNotFoundError,
    WorkbookStructureError,
)

SUPPORTED_EXTENSIONS = frozenset({".xlsx", ".xlsm"})
_OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_REQUIRED_ZIP_PARTS = frozenset({"[Content_Types].xml", "xl/workbook.xml"})
_HASH_CHUNK_SIZE = 1024 * 1024
_ARCHIVE_SCAN_CHUNK = 64 * 1024
_ARCHIVE_RATIO_MIN_BYTES = 1024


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


def _check_file_size(path: Path, config: AppConfig) -> None:
    """Reject oversized files before hashing or decompressing their contents."""

    try:
        size = path.stat().st_size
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
    if size > config.workbook.max_file_bytes:
        raise WorkbookLimitExceededError(
            "The workbook file exceeds the configured on-disk size limit.",
            details={
                "path": str(path),
                "size_bytes": size,
                "limit": config.workbook.max_file_bytes,
            },
        )


def _archive_name_key(name: str) -> str:
    """Normalise a ZIP member name for duplicate/alias detection."""

    normalised = name.replace("\\", "/")
    while normalised.startswith("./"):
        normalised = normalised[2:]
    return posixpath.normpath(normalised)


def _check_archive_entry(info: zipfile.ZipInfo, limits: AppConfig) -> None:
    """Check one ZIP member's metadata before any workbook parsing."""

    if info.flag_bits & 0x1:
        raise CorruptWorkbookError(
            "The workbook archive contains an encrypted ZIP member.",
            details={"path": info.filename, "reason": "encrypted entry"},
        )
    if info.file_size < 0 or info.compress_size < 0:
        raise CorruptWorkbookError(
            "The workbook archive has invalid ZIP size metadata.",
            details={
                "path": info.filename,
                "file_size": info.file_size,
                "compress_size": info.compress_size,
            },
        )
    if info.file_size > limits.workbook.max_uncompressed_bytes:
        raise WorkbookLimitExceededError(
            "A workbook archive member exceeds the uncompressed-size limit.",
            details={
                "path": info.filename,
                "file_size": info.file_size,
                "limit": limits.workbook.max_uncompressed_bytes,
            },
        )
    if info.file_size >= _ARCHIVE_RATIO_MIN_BYTES:
        ratio = info.file_size / max(info.compress_size, 1)
        if ratio > limits.workbook.max_zip_compression_ratio:
            raise WorkbookLimitExceededError(
                "A workbook archive member has a suspicious compression ratio.",
                details={
                    "path": info.filename,
                    "compression_ratio": ratio,
                    "limit": limits.workbook.max_zip_compression_ratio,
                },
            )


def _scan_archive_entry(
    archive: zipfile.ZipFile,
    info: zipfile.ZipInfo,
    path: Path,
    limits: AppConfig,
    *,
    total_uncompressed: int,
) -> int:
    """Stream one member with a hard allocation bound and verify its size."""

    allowance = info.file_size + 1
    read_bytes = 0
    next_total = total_uncompressed
    try:
        with archive.open(info) as member:
            while allowance > 0:
                chunk = member.read(min(_ARCHIVE_SCAN_CHUNK, allowance))
                if not chunk:
                    break
                read_bytes += len(chunk)
                allowance -= len(chunk)
                next_total += len(chunk)
                if read_bytes > info.file_size:
                    raise CorruptWorkbookError(
                        "A workbook archive member is larger than its metadata declares.",
                        details={"path": info.filename, "declared": info.file_size},
                    )
                if next_total > limits.workbook.max_uncompressed_bytes:
                    raise WorkbookLimitExceededError(
                        "The workbook archive exceeds the total uncompressed-size limit.",
                        details={
                            "path": info.filename,
                            "limit": limits.workbook.max_uncompressed_bytes,
                        },
                    )
    except PermissionError as exc:
        raise WorkbookLockedError(
            f"Workbook cannot be read because access was denied: {path}",
            details={"path": str(path), "entry": info.filename},
        ) from exc
    except (
        zipfile.BadZipFile,
        NotImplementedError,
        OSError,
        EOFError,
        RuntimeError,
        zlib.error,
    ) as exc:
        raise CorruptWorkbookError(
            "A workbook archive member could not be read safely.",
            details={"path": info.filename, "reason": type(exc).__name__},
        ) from exc
    if read_bytes != info.file_size:
        raise CorruptWorkbookError(
            "A workbook archive member's size metadata does not match its data.",
            details={
                "path": info.filename,
                "declared": info.file_size,
                "actual": read_bytes,
            },
        )
    return next_total


def _validate_container(path: Path, config: AppConfig) -> None:
    """Validate ZIP structure and decompression bounds before openpyxl parsing."""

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
            infos = archive.infolist()
            if len(infos) > config.workbook.max_zip_entries:
                raise WorkbookLimitExceededError(
                    "The workbook archive has too many entries.",
                    details={
                        "path": str(path),
                        "entries": len(infos),
                        "limit": config.workbook.max_zip_entries,
                    },
                )

            raw_names: set[str] = set()
            normalised_names: set[str] = set()
            names: set[str] = set()
            declared_total = 0
            compressed_total = 0
            for info in infos:
                name = info.filename
                normalised = _archive_name_key(name)
                if name in raw_names or normalised in normalised_names:
                    raise CorruptWorkbookError(
                        "The workbook archive contains duplicate or aliased entries.",
                        details={"path": str(path), "entry": name},
                    )
                raw_names.add(name)
                normalised_names.add(normalised)
                names.add(name)
                _check_archive_entry(info, config)
                declared_total += info.file_size
                compressed_total += info.compress_size
                if declared_total > config.workbook.max_uncompressed_bytes:
                    raise WorkbookLimitExceededError(
                        "The workbook archive exceeds the total uncompressed-size limit.",
                        details={
                            "path": str(path),
                            "limit": config.workbook.max_uncompressed_bytes,
                        },
                    )

            missing = sorted(_REQUIRED_ZIP_PARTS - names)
            if missing:
                raise CorruptWorkbookError(
                    "The workbook package is missing required Excel parts.",
                    details={"path": str(path), "missing_parts": missing},
                )

            if (
                declared_total >= _ARCHIVE_RATIO_MIN_BYTES
                and declared_total / max(compressed_total, 1)
                > config.workbook.max_zip_compression_ratio
            ):
                raise WorkbookLimitExceededError(
                    "The workbook archive has a suspicious overall compression ratio.",
                    details={
                        "path": str(path),
                        "compression_ratio": declared_total / max(compressed_total, 1),
                        "limit": config.workbook.max_zip_compression_ratio,
                    },
                )

            total_uncompressed = 0
            for info in infos:
                total_uncompressed = _scan_archive_entry(
                    archive,
                    info,
                    path,
                    config,
                    total_uncompressed=total_uncompressed,
                )
    except PermissionError as exc:
        raise WorkbookLockedError(
            f"Workbook cannot be read because access was denied: {path}",
            details={"path": str(path)},
        ) from exc
    except (
        zipfile.BadZipFile,
        NotImplementedError,
        OSError,
        EOFError,
        RuntimeError,
        zlib.error,
    ) as exc:
        raise CorruptWorkbookError(
            "The workbook is not a valid XLSX/XLSM package.",
            details={"path": str(path), "reason": type(exc).__name__},
        ) from exc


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
def open_workbook_source(
    path: str | Path,
    *,
    config: AppConfig | None = None,
) -> Iterator[WorkbookSource]:
    """Open a supported workbook with bounded archive inspection."""

    resolved = _resolve_path(path)
    extension = _validate_extension(resolved)
    active_config = config or load_config()
    _check_file_size(resolved, active_config)
    digest, size = _hash_file(resolved)
    if size > active_config.workbook.max_file_bytes:
        raise WorkbookLimitExceededError(
            "The workbook file exceeds the configured on-disk size limit.",
            details={
                "path": str(resolved),
                "size_bytes": size,
                "limit": active_config.workbook.max_file_bytes,
            },
        )
    if size == 0:
        raise CorruptWorkbookError(
            "The workbook file is empty.",
            details={"path": str(resolved), "size_bytes": 0},
        )
    _validate_container(resolved, active_config)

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
