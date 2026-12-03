"""ZIP decompression bounds applied before workbook parsing."""

from __future__ import annotations

import struct
import zipfile
from pathlib import Path

import pytest
from openpyxl import Workbook

from excel_assistant.config import AppConfig
from excel_assistant.errors import CorruptWorkbookError, WorkbookLimitExceededError
from excel_assistant.workbook.source import open_workbook_source

pytestmark = pytest.mark.unit


def _workbook(path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Employees"
    sheet["A1"] = "salary"
    sheet["A2"] = 10
    workbook.save(path)
    return path.resolve()


def _with_workbook_limits(
    config: AppConfig,
    **updates: object,
) -> AppConfig:
    workbook_config = config.workbook.model_copy(update=updates)
    return config.model_copy(update={"workbook": workbook_config})


def _declared_total(path: Path) -> int:
    with zipfile.ZipFile(path) as archive:
        return sum(info.file_size for info in archive.infolist())


def _patch_first_central_uncompressed_size(path: Path, delta: int) -> None:
    data = bytearray(path.read_bytes())
    offset = data.find(b"PK\x01\x02")
    assert offset >= 0, "central directory header not found"
    declared = struct.unpack_from("<I", data, offset + 24)[0]
    struct.pack_into("<I", data, offset + 24, declared + delta)
    path.write_bytes(data)


def _set_last_entry_encryption_flag(path: Path) -> None:
    data = bytearray(path.read_bytes())
    offset = data.rfind(b"PK\x01\x02")
    assert offset >= 0, "central directory header not found"
    flags = struct.unpack_from("<H", data, offset + 8)[0]
    struct.pack_into("<H", data, offset + 8, flags | 0x1)
    path.write_bytes(data)


def test_default_limits_reject_high_compression_ratio(
    config: AppConfig, tmp_path: Path
) -> None:
    path = _workbook(tmp_path / "book.xlsx")
    with zipfile.ZipFile(path, "a", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("xl/bomb.xml", b"A" * 200_000)

    with pytest.raises(
        WorkbookLimitExceededError, match="compression ratio"
    ) as raised:
        with open_workbook_source(path, config=config):
            pass  # pragma: no cover - the context manager must not open
    assert raised.value.code == "workbook_limit_exceeded"


def test_oversized_file_is_rejected_before_hashing(
    config: AppConfig, tmp_path: Path
) -> None:
    path = _workbook(tmp_path / "book.xlsx")
    limited = _with_workbook_limits(config, max_file_bytes=path.stat().st_size - 1)

    with pytest.raises(WorkbookLimitExceededError, match="on-disk size") as raised:
        with open_workbook_source(path, config=limited):
            pass  # pragma: no cover
    assert raised.value.code == "workbook_limit_exceeded"


def test_file_growth_during_hash_is_rejected(
    config: AppConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from excel_assistant.workbook import source as source_module

    path = _workbook(tmp_path / "book.xlsx")
    limited = _with_workbook_limits(config, max_file_bytes=1024 * 1024)

    def oversized_hash(path: Path) -> tuple[str, int]:
        return "0" * 64, limited.workbook.max_file_bytes + 1

    monkeypatch.setattr(source_module, "_hash_file", oversized_hash)
    with pytest.raises(WorkbookLimitExceededError, match="on-disk size"):
        with open_workbook_source(path, config=limited):
            pass  # pragma: no cover


def test_excessive_zip_entry_count_is_rejected(
    config: AppConfig, tmp_path: Path
) -> None:
    path = _workbook(tmp_path / "book.xlsx")
    with zipfile.ZipFile(path) as archive:
        entry_count = len(archive.infolist())
    limited = _with_workbook_limits(config, max_zip_entries=entry_count - 1)

    with pytest.raises(WorkbookLimitExceededError, match="too many entries"):
        with open_workbook_source(path, config=limited):
            pass  # pragma: no cover


def test_uncompressed_size_boundary_is_exact(
    config: AppConfig, tmp_path: Path
) -> None:
    path = _workbook(tmp_path / "book.xlsx")
    total = _declared_total(path)
    at_limit = _with_workbook_limits(config, max_uncompressed_bytes=total)
    below_limit = _with_workbook_limits(config, max_uncompressed_bytes=total - 1)

    with open_workbook_source(path, config=at_limit) as source:
        assert source.path == path
        assert source.workbook_formulas.sheetnames == ["Employees"]

    with pytest.raises(WorkbookLimitExceededError, match="total uncompressed"):
        with open_workbook_source(path, config=below_limit):
            pass  # pragma: no cover


def test_inconsistent_zip_size_metadata_is_rejected(
    config: AppConfig, tmp_path: Path
) -> None:
    path = _workbook(tmp_path / "book.xlsx")
    _patch_first_central_uncompressed_size(path, 10)

    with pytest.raises(CorruptWorkbookError, match="size metadata"):
        with open_workbook_source(path, config=config):
            pass  # pragma: no cover


def test_duplicate_zip_entries_are_rejected(
    config: AppConfig, tmp_path: Path
) -> None:
    path = tmp_path / "duplicate.xlsx"
    content = b"<xml/>"
    with pytest.warns(UserWarning, match="Duplicate name"):
        with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            archive.writestr("[Content_Types].xml", content)
            archive.writestr("xl/workbook.xml", content)
            archive.writestr("xl/workbook.xml", content)

    with pytest.raises(CorruptWorkbookError, match="duplicate or aliased"):
        with open_workbook_source(path, config=config):
            pass  # pragma: no cover


def test_normalized_path_alias_entries_are_rejected(
    config: AppConfig, tmp_path: Path
) -> None:
    path = tmp_path / "alias.xlsx"
    content = b"<xml/>"
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", content)
        archive.writestr("xl/workbook.xml", content)
        archive.writestr("xl/./workbook.xml", content)

    with pytest.raises(CorruptWorkbookError, match="duplicate or aliased"):
        with open_workbook_source(path, config=config):
            pass  # pragma: no cover


def test_encrypted_zip_member_is_rejected(
    config: AppConfig, tmp_path: Path
) -> None:
    path = _workbook(tmp_path / "encrypted.xlsx")
    _set_last_entry_encryption_flag(path)

    with pytest.raises(CorruptWorkbookError, match="encrypted ZIP member"):
        with open_workbook_source(path, config=config):
            pass  # pragma: no cover


def test_crc_mismatch_is_rejected(config: AppConfig, tmp_path: Path) -> None:
    path = tmp_path / "crc.xlsx"
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_STORED) as archive:
        archive.writestr("[Content_Types].xml", b"CONTENT-TYPES-PLACEHOLDER")
        archive.writestr("xl/workbook.xml", b"WORKBOOK-PLACEHOLDER")
    data = path.read_bytes().replace(
        b"CONTENT-TYPES-PLACEHOLDER", b"CONTENT-TYPES-PLACEHOLDXR"
    )
    assert data != path.read_bytes()
    path.write_bytes(data)

    with pytest.raises(CorruptWorkbookError, match="could not be read safely"):
        with open_workbook_source(path, config=config):
            pass  # pragma: no cover


def test_malformed_zip_archive_is_rejected(
    config: AppConfig, tmp_path: Path
) -> None:
    path = tmp_path / "malformed.xlsx"
    path.write_bytes(b"PK\x03\x04not-a-workbook")

    with pytest.raises(CorruptWorkbookError, match="not a valid XLSX/XLSM") as raised:
        with open_workbook_source(path, config=config):
            pass  # pragma: no cover
    assert raised.value.code == "corrupt_workbook"


@pytest.mark.parametrize("extension", [".xlsx", ".xlsm"])
def test_valid_workbooks_remain_compatible(
    config: AppConfig, tmp_path: Path, extension: str
) -> None:
    path = _workbook(tmp_path / f"book{extension}")

    with open_workbook_source(path, config=config) as source:
        assert source.path == path
        assert source.extension == extension
        assert source.is_macro_enabled is (extension == ".xlsm")
        assert source.workbook_formulas.sheetnames == ["Employees"]
        assert source.workbook_values["Employees"]["A2"].value == 10
