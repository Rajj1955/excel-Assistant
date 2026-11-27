"""Safe writer behaviour for Step 7."""

from __future__ import annotations

import hashlib
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.formula import ArrayFormula

from excel_assistant.config import AppConfig
from excel_assistant.enums import FormulaCompatibility, WritePolicy
from excel_assistant.errors import WorkbookLockedError, WorkbookStructureError
from excel_assistant.execution.writer import (
    resolve_output_path,
    write_execution_result,
)
from excel_assistant.schemas.execution import (
    AuditEntry,
    FormulaSpec,
    IndependentValue,
    TableResult,
)


def _make_source(path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Employees"
    sheet["A1"] = "salary"
    sheet["A2"] = 10
    sheet["A3"] = 20
    workbook.save(path)
    return path.resolve()


def _formula() -> FormulaSpec:
    return FormulaSpec(
        formula="=SUM(A2:A3)",
        target_sheet="Employees",
        target_cell="B2",
        explanation="sum salary; profile: modern",
        functions_used=("SUM",),
    )


def _audit(**updates: object) -> AuditEntry:
    values: dict[str, object] = {
        "query": "sum salary",
        "plan_id": "plan-test",
        "ast_hash": "a" * 64,
        "source_path": "source.xlsx",
    }
    values.update(updates)
    return AuditEntry(**values)  # type: ignore[arg-type]


def test_resolve_output_path_uses_configured_suffix(config: AppConfig, tmp_path: Path) -> None:
    source = tmp_path / "book.xlsx"
    assert resolve_output_path(source, config) == tmp_path / "book_assistant.xlsx"


def test_copy_only_writes_formula_audit_and_recalc_without_touching_source(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _make_source(tmp_path / "book.xlsx")
    before = hashlib.sha256(source.read_bytes()).hexdigest()
    value = IndependentValue(value=30)

    outcome = write_execution_result(
        source,
        _audit(formula="=SUM(A2:A3)"),
        config=config,
        formula=_formula(),
        value=value,
    )

    assert outcome.write_policy is WritePolicy.COPY_ONLY
    assert outcome.output_path == source.with_name("book_assistant.xlsx")
    assert outcome.backup_path is None
    assert outcome.formula_written is True
    assert hashlib.sha256(source.read_bytes()).hexdigest() == before

    written = load_workbook(outcome.output_path, data_only=False)
    try:
        assert written["Employees"]["B2"].value == "=SUM(A2:A3)"
        assert written.calculation is not None
        assert written.calculation.fullCalcOnLoad is True
        results = written["Assistant Results"]
        assert results["A1"].value == "run_id"
        assert results["C2"].value == "sum salary"
        assert results["D2"].value == "plan-test"
        assert results["I2"].value == "=SUM(A2:A3)"
        assert results["J2"].value == "30"
    finally:
        written.close()


def test_flagged_legacy_formula_is_written_as_array_formula(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _make_source(tmp_path / "book.xlsx")
    formula = FormulaSpec(
        formula="=SUMPRODUCT(IFERROR('Employees'!A2:A3>0,0))",
        target_sheet="Employees",
        target_cell="B2",
        explanation="legacy mask",
        functions_used=("SUMPRODUCT", "IFERROR"),
        compatibility=FormulaCompatibility.LEGACY,
        requires_legacy_array_entry=True,
    )

    outcome = write_execution_result(
        source,
        _audit(formula=formula.formula),
        config=config,
        formula=formula,
        value=IndependentValue(value=30),
    )

    assert outcome.formula_written is True
    written = load_workbook(outcome.output_path, data_only=False)
    try:
        cell = written["Employees"]["B2"]
        assert isinstance(cell.value, ArrayFormula)
        assert cell.value.ref == "B2"
        assert cell.value.text == formula.formula
        results = written["Assistant Results"]
        assert results["I2"].value == formula.formula
    finally:
        written.close()


def test_unflagged_legacy_formula_remains_a_plain_formula(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _make_source(tmp_path / "book.xlsx")
    formula = FormulaSpec(
        formula="=SUM(A2:A3)",
        target_sheet="Employees",
        target_cell="B2",
        explanation="legacy plain aggregate",
        functions_used=("SUM",),
        compatibility=FormulaCompatibility.LEGACY,
        requires_legacy_array_entry=False,
    )

    outcome = write_execution_result(
        source,
        _audit(formula=formula.formula),
        config=config,
        formula=formula,
        value=IndependentValue(value=30),
    )

    written = load_workbook(outcome.output_path, data_only=False)
    try:
        assert written["Employees"]["B2"].value == formula.formula
    finally:
        written.close()


def test_table_result_is_written_to_a_dedicated_sheet(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _make_source(tmp_path / "book.xlsx")
    table = TableResult(
        columns=("name", "score", "missing"),
        rows=(("Ada", 9.5, None), ("Grace", 10, "=1+1")),
    )

    outcome = write_execution_result(
        source,
        _audit(query="show rows"),
        config=config,
        table=table,
        value=IndependentValue(value=2),
    )

    assert outcome.table_written is True
    written = load_workbook(outcome.output_path, data_only=False)
    try:
        sheet = written[config.write.table_sheet_name]
        assert [cell.value for cell in sheet[1]] == ["name", "score", "missing"]
        assert sheet["A2"].value == "Ada"
        assert sheet["B2"].value == 9.5
        assert sheet["C2"].value is None
        assert sheet["C3"].value == "=1+1"
        assert sheet["C3"].data_type == "s"
        assert "text-prefix-escaped" in outcome.warnings
    finally:
        written.close()


def test_explicit_in_place_with_backup_replaces_source(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _make_source(tmp_path / "book.xlsx")

    outcome = write_execution_result(
        source,
        _audit(),
        config=config,
        policy=WritePolicy.IN_PLACE_WITH_BACKUP,
        formula=_formula(),
        value=IndependentValue(value=30),
    )

    assert outcome.output_path == source
    assert outcome.backup_path is not None
    assert outcome.backup_path.exists()
    assert outcome.backup_path.name.startswith("book.xlsx.")
    written = load_workbook(source, data_only=False)
    try:
        assert written["Employees"]["B2"].value == "=SUM(A2:A3)"
    finally:
        written.close()


def test_failed_replacement_sweeps_new_backup(
    config: AppConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _make_source(tmp_path / "book.xlsx")
    before = source.read_bytes()

    def fail_replace(source_path: Path, destination: Path) -> None:
        raise WorkbookLockedError("locked", details={"path": str(destination)})

    monkeypatch.setattr(
        "excel_assistant.execution.writer._atomic_replace", fail_replace
    )

    with pytest.raises(WorkbookLockedError):
        write_execution_result(
            source,
            _audit(),
            config=config,
            policy=WritePolicy.IN_PLACE_WITH_BACKUP,
            formula=_formula(),
            value=IndependentValue(value=30),
        )

    assert source.read_bytes() == before
    assert not list(tmp_path.glob("*.bak"))
    assert not list(tmp_path.glob(".*"))


def test_locked_source_raises_typed_error(config: AppConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    source = _make_source(tmp_path / "book.xlsx")
    original_open = Path.open

    def deny_source(self: Path, *args: object, **kwargs: object):  # type: ignore[no-untyped-def]
        if self.resolve() == source:
            raise PermissionError("locked")
        return original_open(self, *args, **kwargs)  # type: ignore[arg-type]

    monkeypatch.setattr(Path, "open", deny_source)

    with pytest.raises(WorkbookLockedError):
        write_execution_result(source, _audit(), config=config)


def test_formula_text_and_control_chars_are_escaped_in_results_sheet(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _make_source(tmp_path / "book.xlsx")
    audit = _audit(query="=SUM(1,1)\tunsafe\rtext", warnings=("existing-warning",))

    outcome = write_execution_result(
        source,
        audit,
        config=config,
        value=IndependentValue(value=1),
    )

    written = load_workbook(outcome.output_path, data_only=False)
    try:
        query = written["Assistant Results"]["C2"]
        assert query.value == "=SUM(1,1)unsafetext"
        assert query.data_type == "s"
    finally:
        written.close()
    assert "control-characters-removed" in outcome.warnings
    assert "text-prefix-escaped" in outcome.warnings
    assert "existing-warning" in outcome.warnings


def test_missing_formula_target_sheet_is_a_typed_error(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _make_source(tmp_path / "book.xlsx")
    formula = FormulaSpec(
        formula="=SUM(A2:A3)",
        target_sheet="Missing",
        target_cell="B2",
        functions_used=("SUM",),
    )
    with pytest.raises(WorkbookStructureError):
        write_execution_result(source, _audit(), config=config, formula=formula)
