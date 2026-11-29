"""Checkpoint 4C: safe static pivot worksheet and recipe sidecar writing."""

from __future__ import annotations

import hashlib
import json
import os
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.packaging.custom import StringProperty
from openpyxl.workbook.properties import CalcProperties
from pydantic import ValidationError

from excel_assistant.config import AppConfig, WriteConfig
from excel_assistant.enums import OutputMode, WritePolicy
from excel_assistant.errors import ConfigurationError, ExecutionError, WorkbookLockedError
from excel_assistant.execution.writer import (
    _PIVOT_ARTIFACT_PROPERTY,
    _PIVOT_HELPER_MARKER,
    _PIVOT_HELPER_MARKER_CELL,
    _PIVOT_HELPER_PROPERTY,
    _PIVOT_RECIPE_MARKER,
    _RESULTS_HEADERS,
    _RESULTS_HELPER_PROPERTY,
    _TABLE_HELPER_PROPERTY,
    _canonical_pivot_json,
    _pivot_commit_lock,
    _pivot_helper_provenance,
    _pivot_lock_path,
    _pivot_recipe_payload,
    _results_helper_provenance,
    _pivot_transaction_path,
    resolve_output_path,
    resolve_pivot_recipe_path,
    write_execution_result,
)
from excel_assistant.schemas.execution import (
    AuditEntry,
    ChartData,
    ChartSeries,
    IndependentValue,
    PivotArtifact,
    PivotData,
    PivotRecipe,
    TableResult,
)
from excel_assistant.schemas.nlu import AggregateFunction
from excel_assistant.schemas.plan import ChartType, FieldRef, PivotTotals, PivotValue

pytestmark = pytest.mark.unit

SHEET = "Employees"
DEPARTMENT = FieldRef(key="Employees!C", sheet=SHEET, header="department")
SALARY = FieldRef(key="Employees!D", sheet=SHEET, header="salary")


def _audit() -> AuditEntry:
    return AuditEntry(
        query="sum of salary by department",
        plan_id="plan-pivot",
        ast_hash="a" * 64,
        source_path="source.xlsx",
    )


def _source(
    path: Path,
    *,
    helper_headers: tuple[str, ...] | None = None,
    helper_row: tuple[object, ...] | None = None,
) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["department", "salary"])
    sheet.append(["Sales", 100])
    sheet.append(["Support", 50])
    if helper_headers is not None:
        helper = workbook.create_sheet("Assistant Pivot")
        helper.append(list(helper_headers))
        if helper_row is not None:
            helper.append(list(helper_row))
    workbook.save(path)
    return path.resolve()


def _data(
    *,
    cells: tuple[tuple[str | int | float | bool | None, ...], ...] | None = None,
) -> PivotData:
    return PivotData(
        node_id="pivot1",
        source_sheet=SHEET,
        row_fields=(DEPARTMENT,),
        column_fields=(),
        value_fields=(
            PivotValue(
                field=SALARY,
                function=AggregateFunction.SUM,
                alias="salary_sum",
            ),
        ),
        totals=PivotTotals(rows=False, columns=False, grand=True),
        output_mode=OutputMode.SUMMARY_TABLE,
        headers=("department", "salary_sum"),
        cells=cells
        or (
            ("Sales", 320.0),
            ("Support", 50.0),
            ("(grand total)", 370.0),
        ),
    )


def _artifact(
    data: PivotData,
    config: AppConfig,
    output_path: Path,
    source_hash: str,
) -> PivotArtifact:
    recipe = PivotRecipe(
        source_sheet=data.source_sheet,
        source_hash=source_hash,
        plan_hash=_audit().ast_hash,
        data_hash=data.content_hash,
        row_fields=data.row_fields,
        column_fields=data.column_fields,
        value_fields=data.value_fields,
        filters=data.filters,
        totals=data.totals,
        output_mode=data.output_mode,
        cell_count=data.cell_count,
    )
    return PivotArtifact(
        sheet_name=config.write.pivot_sheet_name,
        anchor_cell=config.write.pivot_anchor_cell,
        recipe=recipe,
        row_count=data.row_count,
        column_count=data.column_count,
        cell_count=data.cell_count,
        recipe_path=str(resolve_pivot_recipe_path(output_path, config)),
    )


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def test_writer_creates_static_summary_and_deterministic_recipe(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before = _sha256(source)
    data = _data()
    output = resolve_output_path(source, config)
    artifact = _artifact(data, config, output, _sha256(source))

    outcome = write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=data,
        pivot_artifact=artifact,
    )

    assert outcome.pivot_written is True
    assert outcome.recipe_written is True
    assert outcome.formula_written is False
    assert outcome.table_written is False
    assert outcome.chart_written is False
    assert "static-pivot-summary" in outcome.warnings
    assert _sha256(source) == before

    written = load_workbook(outcome.output_path, data_only=False)
    try:
        helper = written[config.write.pivot_sheet_name]
        assert [helper.cell(row=1, column=index).value for index in (1, 2)] == [
            "department",
            "salary_sum",
        ]
        assert [helper.cell(row=row, column=1).value for row in (2, 3, 4)] == [
            "Sales",
            "Support",
            "(grand total)",
        ]
        assert [helper.cell(row=row, column=2).value for row in (2, 3, 4)] == [
            320.0,
            50.0,
            370.0,
        ]
        assert all(
            cell.data_type != "f"
            for row in helper.iter_rows()
            for cell in row
        )
        assert helper[_PIVOT_HELPER_MARKER_CELL].value == _PIVOT_HELPER_MARKER
        provenance = next(
            item
            for item in written.custom_doc_props.props
            if item.name == _PIVOT_HELPER_PROPERTY
        )
        assert provenance.value == _pivot_helper_provenance(
            config.write.pivot_sheet_name
        )
        artifact_property = next(
            item
            for item in written.custom_doc_props.props
            if item.name == _PIVOT_ARTIFACT_PROPERTY
        )
        assert artifact_property.value == artifact.artifact_hash
        assert getattr(written.calculation, "fullCalcOnLoad", None) is not True
    finally:
        written.close()

    recipe_path = resolve_pivot_recipe_path(outcome.output_path, config)
    assert recipe_path.exists()
    payload = json.loads(recipe_path.read_text(encoding="utf-8"))
    assert payload["generated_by"] == _PIVOT_RECIPE_MARKER
    assert payload["recipe_version"] == 1
    assert payload["static_summary"] is True
    assert payload["source_hash"] == before
    assert payload["plan_hash"] == _audit().ast_hash
    assert payload["data_hash"] == data.content_hash
    assert payload["cell_count"] == data.cell_count
    assert payload["totals"]["grand"] is True
    assert payload["value_fields"][0]["function"] == "sum"
    assert payload["recipe_hash"] == artifact.recipe_hash
    assert payload["artifact_hash"] == artifact.artifact_hash
    assert payload["artifact"]["sheet_name"] == config.write.pivot_sheet_name
    assert payload["artifact"]["recipe_path"] == str(recipe_path)


def test_writer_replaces_generated_pair_deterministically(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before = _sha256(source)
    output = resolve_output_path(source, config)
    first_data = _data()
    first_artifact = _artifact(first_data, config, output, before)
    write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=first_data,
        pivot_artifact=first_artifact,
    )
    recipe_path = resolve_pivot_recipe_path(output, config)
    first_recipe = recipe_path.read_bytes()

    second_data = _data(
        cells=(
            ("Sales", 999.0),
            ("Support", 50.0),
            ("(grand total)", 1049.0),
        )
    )
    second_artifact = _artifact(second_data, config, output, before)
    outcome = write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=second_data,
        pivot_artifact=second_artifact,
    )

    assert "pivot-sheet-created" in outcome.warnings
    assert "pivot-recipe-replaced" in outcome.warnings
    assert outcome.pivot_written is True
    assert _sha256(source) == before
    written = load_workbook(outcome.output_path)
    try:
        assert written[config.write.pivot_sheet_name]["B2"].value == 999.0
    finally:
        written.close()
    second_recipe = recipe_path.read_bytes()
    assert second_recipe != first_recipe
    assert json.loads(second_recipe)["artifact_hash"] == second_artifact.artifact_hash

    repeated = write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=second_data,
        pivot_artifact=second_artifact,
    )
    assert repeated.recipe_written is True
    assert recipe_path.read_bytes() == second_recipe


def test_writer_replaces_proven_generated_helper_sheet(
    config: AppConfig, tmp_path: Path
) -> None:
    data = _data()
    source = _source(
        tmp_path / "book.xlsx",
        helper_headers=data.headers,
        helper_row=("OLD", 999),
    )
    written = load_workbook(source)
    helper = written[config.write.pivot_sheet_name]
    helper[_PIVOT_HELPER_MARKER_CELL] = _PIVOT_HELPER_MARKER
    written.custom_doc_props.append(
        StringProperty(
            name=_PIVOT_HELPER_PROPERTY,
            value=_pivot_helper_provenance(config.write.pivot_sheet_name),
        )
    )
    written.save(source)
    written.close()

    output = resolve_output_path(source, config)
    artifact = _artifact(data, config, output, _sha256(source))
    outcome = write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=data,
        pivot_artifact=artifact,
    )

    assert "pivot-sheet-replaced" in outcome.warnings
    written = load_workbook(outcome.output_path)
    try:
        assert written[config.write.pivot_sheet_name]["A2"].value == "Sales"
    finally:
        written.close()


def test_writer_rejects_user_sheet_collision_without_writing(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(
        tmp_path / "book.xlsx",
        helper_headers=("department", "salary_sum"),
        helper_row=("KEEP", 999),
    )
    before = _sha256(source)
    data = _data()
    output = resolve_output_path(source, config)
    artifact = _artifact(data, config, output, before)

    with pytest.raises(ConfigurationError, match="collides with an existing worksheet"):
        write_execution_result(
            source,
            _audit(),
            config=config,
            pivot_data=data,
            pivot_artifact=artifact,
        )

    assert _sha256(source) == before
    assert not output.exists()
    assert not resolve_pivot_recipe_path(output, config).exists()
    written = load_workbook(source)
    try:
        assert written[config.write.pivot_sheet_name]["A2"].value == "KEEP"
    finally:
        written.close()


@pytest.mark.parametrize(
    ("marker", "provenance"),
    [(False, True), (True, False)],
)
def test_writer_rejects_helper_without_full_provenance(
    config: AppConfig,
    tmp_path: Path,
    *,
    marker: bool,
    provenance: bool,
) -> None:
    path = tmp_path / "book.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["department", "salary"])
    helper = workbook.create_sheet(config.write.pivot_sheet_name)
    helper.append(list(_data().headers))
    if marker:
        helper[_PIVOT_HELPER_MARKER_CELL] = _PIVOT_HELPER_MARKER
    workbook.save(path)
    if provenance:
        written = load_workbook(path)
        written.custom_doc_props.append(
            StringProperty(
                name=_PIVOT_HELPER_PROPERTY,
                value=_pivot_helper_provenance(config.write.pivot_sheet_name),
            )
        )
        written.save(path)
        written.close()

    before = _sha256(path)
    data = _data()
    output = resolve_output_path(path, config)
    artifact = _artifact(data, config, output, before)
    with pytest.raises(ConfigurationError, match="collides with an existing worksheet"):
        write_execution_result(
            path,
            _audit(),
            config=config,
            pivot_data=data,
            pivot_artifact=artifact,
        )
    assert _sha256(path) == before
    assert not output.exists()


def test_writer_rejects_helper_with_header_mismatch(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(
        tmp_path / "book.xlsx",
        helper_headers=("department", "other"),
        helper_row=("KEEP", 999),
    )
    written = load_workbook(source)
    helper = written[config.write.pivot_sheet_name]
    helper[_PIVOT_HELPER_MARKER_CELL] = _PIVOT_HELPER_MARKER
    written.custom_doc_props.append(
        StringProperty(
            name=_PIVOT_HELPER_PROPERTY,
            value=_pivot_helper_provenance(config.write.pivot_sheet_name),
        )
    )
    written.save(source)
    written.close()

    before = _sha256(source)
    data = _data()
    output = resolve_output_path(source, config)
    artifact = _artifact(data, config, output, before)
    with pytest.raises(ConfigurationError, match="collides with an existing worksheet"):
        write_execution_result(
            source,
            _audit(),
            config=config,
            pivot_data=data,
            pivot_artifact=artifact,
        )
    assert _sha256(source) == before
    assert not output.exists()


def test_writer_rejects_non_generated_sidecar(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    output = resolve_output_path(source, config)
    recipe_path = resolve_pivot_recipe_path(output, config)
    recipe_path.write_text('{"user": "data"}', encoding="utf-8")
    before = _sha256(source)
    data = _data()
    artifact = _artifact(data, config, output, before)

    with pytest.raises(ExecutionError, match="collides with an existing file"):
        write_execution_result(
            source,
            _audit(),
            config=config,
            pivot_data=data,
            pivot_artifact=artifact,
        )
    assert _sha256(source) == before
    assert not output.exists()
    assert recipe_path.read_text(encoding="utf-8") == '{"user": "data"}'


def test_writer_rejects_inconsistent_recipe_before_writing(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before = _sha256(source)
    output = resolve_output_path(source, config)
    data = _data()
    artifact = _artifact(data, config, output, before)
    tampered = artifact.recipe.model_copy(
        update={"cell_count": artifact.recipe.cell_count + 1}
    )
    bad_artifact = artifact.model_copy(update={"recipe": tampered})

    with pytest.raises(ExecutionError, match="does not match"):
        write_execution_result(
            source,
            _audit(),
            config=config,
            pivot_data=data,
            pivot_artifact=bad_artifact,
        )
    assert _sha256(source) == before
    assert not output.exists()
    assert not resolve_pivot_recipe_path(output, config).exists()


def test_writer_rolls_back_workbook_when_recipe_replace_fails(
    config: AppConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before = _sha256(source)
    output = resolve_output_path(source, config)
    first_data = _data()
    first_artifact = _artifact(first_data, config, output, before)
    first = write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=first_data,
        pivot_artifact=first_artifact,
    )
    recipe_path = resolve_pivot_recipe_path(first.output_path, config)
    first_payload = recipe_path.read_bytes()

    second_data = _data(cells=(("Sales", 999.0),))
    second_artifact = _artifact(second_data, config, output, before)
    calls: list[Path] = []

    def fail_recipe_replace(origin: Path, destination: Path) -> None:
        calls.append(destination)
        if destination == recipe_path:
            raise WorkbookLockedError("locked", details={"path": str(destination)})
        os.replace(origin, destination)

    monkeypatch.setattr(
        "excel_assistant.execution.writer._atomic_replace", fail_recipe_replace
    )

    with pytest.raises(WorkbookLockedError):
        write_execution_result(
            source,
            _audit(),
            config=config,
            pivot_data=second_data,
            pivot_artifact=second_artifact,
        )

    assert _sha256(source) == before
    assert output in calls and recipe_path in calls
    assert calls.index(output) < calls.index(recipe_path)
    assert recipe_path.read_bytes() == first_payload
    assert not recipe_path.with_name(f"{recipe_path.stem}.txn.json").exists()
    written = load_workbook(output)
    try:
        assert written[config.write.pivot_sheet_name]["B2"].value == 320.0
    finally:
        written.close()


def test_copy_only_rejects_user_pivot_sheet_without_recipe(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    output = resolve_output_path(source, config)
    workbook = Workbook()
    notes = workbook.active
    notes.title = "Notes"
    notes["A1"] = "keep me"
    user_sheet = workbook.create_sheet(config.write.pivot_sheet_name)
    user_sheet["A1"] = "USER DATA"
    workbook.save(output)
    before_source = _sha256(source)
    before_output = _sha256(output)

    with pytest.raises(ConfigurationError, match="collides"):
        write_execution_result(
            source,
            _audit(),
            config=config,
            pivot_data=_data(),
            pivot_artifact=_artifact(_data(), config, output, before_source),
        )

    assert _sha256(source) == before_source
    assert _sha256(output) == before_output
    assert not resolve_pivot_recipe_path(output, config).exists()


def test_copy_only_rejects_user_pivot_sheet_with_existing_recipe(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before_source = _sha256(source)
    output = resolve_output_path(source, config)
    data = _data()
    write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=data,
        pivot_artifact=_artifact(data, config, output, before_source),
    )
    recipe_path = resolve_pivot_recipe_path(output, config)
    before_recipe = recipe_path.read_bytes()
    workbook = load_workbook(output)
    del workbook[config.write.pivot_sheet_name]
    user_sheet = workbook.create_sheet(config.write.pivot_sheet_name)
    user_sheet["A1"] = "USER DATA"
    workbook.save(output)
    before_output = _sha256(output)

    with pytest.raises(ConfigurationError, match="collides"):
        write_execution_result(
            source,
            _audit(),
            config=config,
            pivot_data=data,
            pivot_artifact=_artifact(data, config, output, before_source),
        )

    assert _sha256(output) == before_output
    assert recipe_path.read_bytes() == before_recipe


def test_copy_only_rejects_user_table_sheet(config: AppConfig, tmp_path: Path) -> None:
    source = _source(tmp_path / "book.xlsx")
    output = resolve_output_path(source, config)
    workbook = Workbook()
    workbook.active.title = "Notes"
    workbook.create_sheet(config.write.table_sheet_name)["A1"] = "USER DATA"
    workbook.save(output)
    before_source = _sha256(source)
    before_output = _sha256(output)
    data = _data()

    with pytest.raises(ConfigurationError, match="collides"):
        write_execution_result(
            source,
            _audit(),
            config=config,
            table=TableResult(columns=("value",), rows=((1,),)),
            pivot_data=data,
            pivot_artifact=_artifact(data, config, output, before_source),
        )

    assert _sha256(source) == before_source
    assert _sha256(output) == before_output


def test_pivot_output_never_requests_recalculation(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    workbook = load_workbook(source)
    workbook.calculation = CalcProperties(
        calcMode="auto", fullCalcOnLoad=True, forceFullCalc=True
    )
    workbook.save(source)
    data = _data()

    output = resolve_output_path(source, config)
    write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=data,
        pivot_artifact=_artifact(data, config, output, _sha256(source)),
    )

    written = load_workbook(resolve_output_path(source, config))
    try:
        assert written.calculation is not None
        assert written.calculation.calcMode == "manual"
        assert written.calculation.fullCalcOnLoad is not True
        assert written.calculation.forceFullCalc is not True
    finally:
        written.close()


def test_recipe_tampering_during_workbook_replace_is_rolled_back(
    config: AppConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before_source = _sha256(source)
    output = resolve_output_path(source, config)
    first_data = _data()
    write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=first_data,
        pivot_artifact=_artifact(first_data, config, output, before_source),
    )
    recipe_path = resolve_pivot_recipe_path(output, config)
    first_payload = recipe_path.read_bytes()
    second_data = _data(cells=(("Sales", 999.0),))

    def tamper_during_commit(origin: Path, destination: Path) -> None:
        if destination == output:
            recipe_path.write_bytes(b'{"tampered":true}')
        os.replace(origin, destination)

    monkeypatch.setattr(
        "excel_assistant.execution.writer._atomic_replace", tamper_during_commit
    )
    with pytest.raises(ExecutionError, match="changed before"):
        write_execution_result(
            source,
            _audit(),
            config=config,
            pivot_data=second_data,
            pivot_artifact=_artifact(second_data, config, output, before_source),
        )

    assert _sha256(source) == before_source
    assert recipe_path.read_bytes() == first_payload
    written = load_workbook(output)
    try:
        assert written[config.write.pivot_sheet_name]["B2"].value == 320.0
    finally:
        written.close()
    assert not recipe_path.with_name(f"{recipe_path.stem}.txn.json").exists()


def test_interrupted_pair_commit_is_recovered_on_next_write(
    config: AppConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before_source = _sha256(source)
    output = resolve_output_path(source, config)
    first_data = _data()
    write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=first_data,
        pivot_artifact=_artifact(first_data, config, output, before_source),
    )
    recipe_path = resolve_pivot_recipe_path(output, config)
    first_payload = recipe_path.read_bytes()
    second_data = _data(cells=(("Sales", 999.0),))

    class _Interrupted(Exception):
        pass

    def crash_after_workbook(origin: Path, destination: Path) -> None:
        if destination == output:
            os.replace(origin, destination)
            raise _Interrupted()
        os.replace(origin, destination)

    with monkeypatch.context() as patch:
        patch.setattr(
            "excel_assistant.execution.writer._atomic_replace", crash_after_workbook
        )
        with pytest.raises(_Interrupted):
            write_execution_result(
                source,
                _audit(),
                config=config,
                pivot_data=second_data,
                pivot_artifact=_artifact(second_data, config, output, before_source),
            )

    assert recipe_path.read_bytes() == first_payload
    assert recipe_path.with_name(f"{recipe_path.stem}.txn.json").exists()
    write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=second_data,
        pivot_artifact=_artifact(second_data, config, output, before_source),
    )
    written = load_workbook(output)
    try:
        assert written[config.write.pivot_sheet_name]["B2"].value == 999.0
    finally:
        written.close()
    assert not recipe_path.with_name(f"{recipe_path.stem}.txn.json").exists()


def test_orphaned_recipe_after_workbook_deletion_is_recovered(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before_source = _sha256(source)
    output = resolve_output_path(source, config)
    data = _data()
    write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=data,
        pivot_artifact=_artifact(data, config, output, before_source),
    )
    recipe_path = resolve_pivot_recipe_path(output, config)
    output.unlink()

    outcome = write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=data,
        pivot_artifact=_artifact(data, config, output, before_source),
    )

    assert outcome.pivot_written and outcome.recipe_written
    assert output.exists() and recipe_path.exists()


def test_orphaned_recipe_after_non_generated_replacement_is_recovered(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before_source = _sha256(source)
    output = resolve_output_path(source, config)
    data = _data()
    write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=data,
        pivot_artifact=_artifact(data, config, output, before_source),
    )
    recipe_path = resolve_pivot_recipe_path(output, config)
    _source(output)

    outcome = write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=data,
        pivot_artifact=_artifact(data, config, output, before_source),
    )

    assert outcome.pivot_written and outcome.recipe_written
    written = load_workbook(output)
    try:
        assert config.write.pivot_sheet_name in written.sheetnames
    finally:
        written.close()
    assert recipe_path.exists()


def test_concurrent_pivot_write_is_rejected_while_lock_is_held(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before_source = _sha256(source)
    output = resolve_output_path(source, config)
    data = _data()
    artifact = _artifact(data, config, output, before_source)
    lock_path = _pivot_lock_path(resolve_pivot_recipe_path(output, config))

    with _pivot_commit_lock(lock_path):
        with pytest.raises(WorkbookLockedError, match="lock"):
            write_execution_result(
                source,
                _audit(),
                config=config,
                pivot_data=data,
                pivot_artifact=artifact,
            )

    assert _sha256(source) == before_source
    assert not output.exists()
    assert not resolve_pivot_recipe_path(output, config).exists()


def test_copy_only_rejects_user_results_sheet(config: AppConfig, tmp_path: Path) -> None:
    source = _source(tmp_path / "book.xlsx")
    output = resolve_output_path(source, config)
    workbook = Workbook()
    workbook.active.title = "Notes"
    workbook["Notes"]["A1"] = "KEEP"
    workbook.create_sheet(config.write.results_sheet_name)["A1"] = "USER_SENTINEL"
    workbook.save(output)
    before_source = _sha256(source)
    before_output = _sha256(output)
    data = _data()

    with pytest.raises(ConfigurationError, match="results helper sheet name"):
        write_execution_result(
            source,
            _audit(),
            config=config,
            pivot_data=data,
            pivot_artifact=_artifact(data, config, output, before_source),
        )

    assert _sha256(source) == before_source
    assert _sha256(output) == before_output
    assert not resolve_pivot_recipe_path(output, config).exists()


@pytest.mark.parametrize("helper_name", ["Assistant Table", "assistant table"])
def test_in_place_rejects_user_table_sheet(
    config: AppConfig, tmp_path: Path, *, helper_name: str
) -> None:
    source = _source(tmp_path / "book.xlsx")
    workbook = load_workbook(source)
    helper = workbook.create_sheet(helper_name)
    helper["A1"] = "v"
    helper["A2"] = "USER_TABLE"
    workbook.save(source)
    workbook.close()
    before = _sha256(source)

    with pytest.raises(ConfigurationError, match="table helper sheet name"):
        write_execution_result(
            source,
            _audit(),
            config=config,
            policy=WritePolicy.IN_PLACE,
            table=TableResult(columns=("v",), rows=((999,),)),
        )

    assert _sha256(source) == before
    written = load_workbook(source)
    try:
        matching = next(
            item
            for item in written.sheetnames
            if item.strip().casefold() == config.write.table_sheet_name.casefold()
        )
        assert written[matching]["A2"].value == "USER_TABLE"
    finally:
        written.close()


def test_generated_results_and_table_helpers_carry_provenance(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    outcome = write_execution_result(
        source,
        _audit(),
        config=config,
        table=TableResult(columns=("v",), rows=((1,),)),
    )
    written = load_workbook(outcome.output_path)
    try:
        assert config.write.results_sheet_name in written.sheetnames
        assert config.write.table_sheet_name in written.sheetnames
        assert any(
            item.name == _RESULTS_HELPER_PROPERTY
            for item in written.custom_doc_props.props
        )
        assert any(
            item.name == _TABLE_HELPER_PROPERTY
            for item in written.custom_doc_props.props
        )
    finally:
        written.close()


def test_journal_write_failure_cleans_transaction_backups(
    config: AppConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before = _sha256(source)
    output = resolve_output_path(source, config)
    first = _data()
    write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=first,
        pivot_artifact=_artifact(first, config, output, before),
    )
    recipe_path = resolve_pivot_recipe_path(output, config)
    first_recipe = recipe_path.read_bytes()

    def fail_journal(transaction: object) -> None:
        raise ExecutionError("simulated journal failure")

    monkeypatch.setattr(
        "excel_assistant.execution.writer._write_pivot_transaction", fail_journal
    )
    second = _data(cells=(("Sales", 999.0),))
    with pytest.raises(ExecutionError, match="simulated journal failure"):
        write_execution_result(
            source,
            _audit(),
            config=config,
            pivot_data=second,
            pivot_artifact=_artifact(second, config, output, before),
        )

    assert not list(tmp_path.glob(".*"))
    assert not _pivot_transaction_path(recipe_path).exists()
    assert recipe_path.read_bytes() == first_recipe


@pytest.mark.parametrize(
    "failure",
    [
        pytest.param(
            ExecutionError("simulated journal failure"), id="typed"
        ),
        pytest.param(
            RuntimeError("simulated journal crash"), id="unexpected"
        ),
    ],
)
def test_journal_setup_failure_cleans_in_place_backup(
    config: AppConfig,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    failure: BaseException,
) -> None:
    source = _source(tmp_path / "book.xlsx")
    first = _data()
    write_execution_result(
        source,
        _audit(),
        config=config,
        policy=WritePolicy.IN_PLACE_WITH_BACKUP,
        pivot_data=first,
        pivot_artifact=_artifact(first, config, source, _sha256(source)),
    )
    recipe_path = resolve_pivot_recipe_path(source, config)
    first_recipe = recipe_path.read_bytes()

    sentinel_backup = tmp_path / "unrelated.bak"
    sentinel_backup.write_bytes(b"pre-existing backup")
    sentinel_dotfile = tmp_path / ".unrelated.txn.json"
    sentinel_dotfile.write_text("pre-existing transaction", encoding="utf-8")
    existing_backups = set(tmp_path.glob("*.bak"))
    existing_dotfiles = set(tmp_path.glob(".*"))
    source_hash = _sha256(source)

    def fail_journal(transaction: object) -> None:
        raise failure

    monkeypatch.setattr(
        "excel_assistant.execution.writer._write_pivot_transaction", fail_journal
    )
    second = _data(cells=(("Sales", 999.0),))
    with pytest.raises(type(failure)):
        write_execution_result(
            source,
            _audit(),
            config=config,
            policy=WritePolicy.IN_PLACE_WITH_BACKUP,
            pivot_data=second,
            pivot_artifact=_artifact(second, config, source, source_hash),
        )

    assert set(tmp_path.glob("*.bak")) == existing_backups
    assert set(tmp_path.glob(".*")) == existing_dotfiles
    assert sentinel_backup.read_bytes() == b"pre-existing backup"
    assert sentinel_dotfile.read_text(encoding="utf-8") == "pre-existing transaction"
    assert not _pivot_transaction_path(recipe_path).exists()
    assert recipe_path.read_bytes() == first_recipe
    assert _sha256(source) == source_hash


def test_successful_in_place_write_retains_backup(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before = _sha256(source)
    data = _data()

    outcome = write_execution_result(
        source,
        _audit(),
        config=config,
        policy=WritePolicy.IN_PLACE_WITH_BACKUP,
        pivot_data=data,
        pivot_artifact=_artifact(data, config, source, before),
    )

    assert outcome.backup_path is not None
    assert outcome.backup_path.exists()
    assert _sha256(outcome.backup_path) == before


def test_failed_orphan_recovery_preserves_sidecar(
    config: AppConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before = _sha256(source)
    output = resolve_output_path(source, config)
    data = _data()
    write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=data,
        pivot_artifact=_artifact(data, config, output, before),
    )
    recipe_path = resolve_pivot_recipe_path(output, config)
    first_recipe = recipe_path.read_bytes()
    output.unlink()

    monkeypatch.setattr(
        "excel_assistant.execution.writer._save_workbook",
        lambda workbook, destination: (_ for _ in ()).throw(
            ExecutionError("simulated save failure")
        ),
    )
    with pytest.raises(ExecutionError, match="simulated save failure"):
        write_execution_result(
            source,
            _audit(),
            config=config,
            pivot_data=data,
            pivot_artifact=_artifact(data, config, output, before),
        )

    assert recipe_path.read_bytes() == first_recipe


def test_post_replace_sidecar_tamper_is_rolled_back(
    config: AppConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before = _sha256(source)
    output = resolve_output_path(source, config)
    first = _data()
    write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=first,
        pivot_artifact=_artifact(first, config, output, before),
    )
    recipe_path = resolve_pivot_recipe_path(output, config)
    first_recipe = recipe_path.read_bytes()
    second = _data(cells=(("Sales", 999.0),))

    tampered = False

    def tamper_after(origin: Path, destination: Path) -> None:
        nonlocal tampered
        os.replace(origin, destination)
        if destination == recipe_path and not tampered:
            tampered = True
            destination.write_bytes(b'{"post-tampered":true}')

    monkeypatch.setattr(
        "excel_assistant.execution.writer._atomic_replace", tamper_after
    )
    with pytest.raises(ExecutionError, match="changed after it was replaced"):
        write_execution_result(
            source,
            _audit(),
            config=config,
            pivot_data=second,
            pivot_artifact=_artifact(second, config, output, before),
        )

    assert recipe_path.read_bytes() == first_recipe
    written = load_workbook(output)
    try:
        assert written[config.write.pivot_sheet_name]["B2"].value == 320.0
    finally:
        written.close()
    assert not _pivot_transaction_path(recipe_path).exists()
    assert not list(tmp_path.glob(".*"))


def test_corrupt_journal_is_quarantined(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before = _sha256(source)
    output = resolve_output_path(source, config)
    data = _data()
    write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=data,
        pivot_artifact=_artifact(data, config, output, before),
    )
    recipe_path = resolve_pivot_recipe_path(output, config)
    journal = _pivot_transaction_path(recipe_path)
    journal.write_bytes(b"{bad json")

    outcome = write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=data,
        pivot_artifact=_artifact(data, config, output, before),
    )

    assert outcome.pivot_written is True
    assert not journal.exists()
    assert list(tmp_path.glob("*.corrupt.json"))


def test_missing_journal_with_inconsistent_pair_is_quarantined(
    config: AppConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before = _sha256(source)
    output = resolve_output_path(source, config)
    first = _data()
    write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=first,
        pivot_artifact=_artifact(first, config, output, before),
    )
    recipe_path = resolve_pivot_recipe_path(output, config)
    second = _data(cells=(("Sales", 999.0),))

    class _Interrupted(Exception):
        pass

    def crash_after_workbook(origin: Path, destination: Path) -> None:
        os.replace(origin, destination)
        if destination == output:
            raise _Interrupted()

    with monkeypatch.context() as patch:
        patch.setattr(
            "excel_assistant.execution.writer._atomic_replace", crash_after_workbook
        )
        with pytest.raises(_Interrupted):
            write_execution_result(
                source,
                _audit(),
                config=config,
                pivot_data=second,
                pivot_artifact=_artifact(second, config, output, before),
            )

    _pivot_transaction_path(recipe_path).unlink()
    outcome = write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=second,
        pivot_artifact=_artifact(second, config, output, before),
    )

    assert outcome.pivot_written is True
    assert list(tmp_path.glob("*.quarantine.*"))


def test_journal_unlink_failure_does_not_fail_commit(
    config: AppConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before = _sha256(source)
    output = resolve_output_path(source, config)
    first = _data()
    write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=first,
        pivot_artifact=_artifact(first, config, output, before),
    )
    recipe_path = resolve_pivot_recipe_path(output, config)
    journal = _pivot_transaction_path(recipe_path)
    second = _data(cells=(("Sales", 999.0),))
    original_unlink = Path.unlink

    def flaky_unlink(path: Path, *args: object, **kwargs: object) -> None:
        if path == journal:
            raise PermissionError("simulated journal unlink failure")
        original_unlink(path, *args, **kwargs)

    with monkeypatch.context() as patch:
        patch.setattr(Path, "unlink", flaky_unlink)
        outcome = write_execution_result(
            source,
            _audit(),
            config=config,
            pivot_data=second,
            pivot_artifact=_artifact(second, config, output, before),
        )

    assert outcome.pivot_written is True
    written = load_workbook(output)
    try:
        assert written[config.write.pivot_sheet_name]["B2"].value == 999.0
    finally:
        written.close()
    assert not list(tmp_path.glob(".*"))

    healed = write_execution_result(
        source,
        _audit(),
        config=config,
        pivot_data=second,
        pivot_artifact=_artifact(second, config, output, before),
    )
    assert healed.recipe_written is True
    assert not journal.exists()


def test_forged_orphan_sidecar_is_rejected(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before = _sha256(source)
    output = resolve_output_path(source, config)
    recipe_path = resolve_pivot_recipe_path(output, config)
    forged = _data(cells=(("Sales", 777.0),))
    forged_recipe = PivotRecipe(
        source_sheet=forged.source_sheet,
        source_hash="f" * 64,
        plan_hash=_audit().ast_hash,
        data_hash=forged.content_hash,
        row_fields=forged.row_fields,
        column_fields=forged.column_fields,
        value_fields=forged.value_fields,
        filters=forged.filters,
        totals=forged.totals,
        output_mode=forged.output_mode,
        cell_count=forged.cell_count,
    )
    forged_artifact = PivotArtifact(
        sheet_name=config.write.pivot_sheet_name,
        anchor_cell=config.write.pivot_anchor_cell,
        recipe=forged_recipe,
        row_count=forged.row_count,
        column_count=forged.column_count,
        cell_count=forged.cell_count,
        recipe_path=str(recipe_path),
    )
    raw = _canonical_pivot_json(_pivot_recipe_payload(forged_artifact))
    recipe_path.write_bytes(raw)

    with pytest.raises(ExecutionError, match="different source workbook"):
        write_execution_result(
            source,
            _audit(),
            config=config,
            pivot_data=forged,
            pivot_artifact=_artifact(forged, config, output, before),
        )

    assert recipe_path.read_bytes() == raw
    assert not output.exists()
    assert not list(tmp_path.glob(".*"))


def test_partial_lock_file_is_quarantined_and_reacquired(
    config: AppConfig, tmp_path: Path
) -> None:
    lock_path = _pivot_lock_path(resolve_pivot_recipe_path(tmp_path / "book.xlsx", config))
    lock_path.write_bytes(b"partial-marker")

    with _pivot_commit_lock(lock_path):
        pass

    assert list(tmp_path.glob("*.stale*"))
    assert lock_path.read_bytes().decode("utf-8").endswith("\n")
    with _pivot_commit_lock(lock_path):
        pass


def test_phase3_chart_destination_helper_collision_is_non_destructive(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    output = resolve_output_path(source, config)
    workbook = Workbook()
    workbook.active.title = "Notes"
    workbook.create_sheet(config.write.chart_sheet_name)["A1"] = "USER CHART"
    workbook.save(output)
    before = _sha256(output)
    chart = ChartData(
        node_id="chart1",
        chart_type=ChartType.COLUMN,
        title="Pay by department",
        source_sheet=SHEET,
        category_header="department",
        categories=("Sales", "Support"),
        value_headers=("salary",),
        series=(ChartSeries(name="salary", values=(100.0, 50.0)),),
    )

    with pytest.raises(ConfigurationError, match="chart helper sheet name"):
        write_execution_result(source, _audit(), config=config, chart=chart)

    assert _sha256(output) == before


def test_resolve_pivot_recipe_path_rejects_unsafe_suffix(
    config: AppConfig, tmp_path: Path
) -> None:
    active = config.model_copy(
        update={
            "write": config.write.model_copy(
                update={"pivot_recipe_suffix": "../evil.json"}
            )
        }
    )

    with pytest.raises(ConfigurationError, match="safe single-filename"):
        resolve_pivot_recipe_path(tmp_path / "book.xlsx", active)


@pytest.mark.parametrize(
    "suffix",
    ["../evil.json", "..\\evil.json", ".pivot.json/../x.json", ".pivot.json\x00"],
)
def test_write_config_rejects_unsafe_pivot_recipe_suffix(suffix: str) -> None:
    with pytest.raises(ValidationError, match="safe single-filename"):
        WriteConfig(pivot_recipe_suffix=suffix)


def _results_source(
    path: Path, *, sheet_name: str, generated: bool = False
) -> Path:
    workbook = Workbook()
    workbook.active.title = "Notes"
    workbook["Notes"]["A1"] = "KEEP"
    results = workbook.create_sheet(sheet_name)
    if generated:
        for column, header in enumerate(_RESULTS_HEADERS, start=1):
            results.cell(row=1, column=column, value=header)
        workbook.custom_doc_props.append(
            StringProperty(
                name=_RESULTS_HELPER_PROPERTY,
                value=_results_helper_provenance(sheet_name),
            )
        )
    else:
        results["A1"] = "USER OWNED"
        results["A2"] = "keep me"
    workbook.save(path)
    workbook.close()
    return path.resolve()


@pytest.mark.parametrize("policy", [WritePolicy.COPY_ONLY, WritePolicy.IN_PLACE_WITH_BACKUP])
@pytest.mark.parametrize("sheet_name", ["Assistant Results", "assistant results"])
def test_user_results_sheet_is_not_modified_in_any_policy(
    config: AppConfig, tmp_path: Path, policy: WritePolicy, sheet_name: str
) -> None:
    source = _results_source(tmp_path / "book.xlsx", sheet_name=sheet_name)
    before = _sha256(source)

    with pytest.raises(ConfigurationError, match="results helper sheet name"):
        write_execution_result(
            source,
            _audit(),
            config=config,
            policy=policy,
            value=IndependentValue(value=1),
        )

    assert _sha256(source) == before
    written = load_workbook(source)
    try:
        sheet = written[sheet_name]
        assert sheet["A1"].value == "USER OWNED"
        assert sheet["A2"].value == "keep me"
        assert sheet.max_row == 2
        assert written["Notes"]["A1"].value == "KEEP"
        assert not any(
            item.name == _RESULTS_HELPER_PROPERTY
            for item in written.custom_doc_props.props
        )
    finally:
        written.close()
    if policy is WritePolicy.COPY_ONLY:
        assert not resolve_output_path(source, config, policy=policy).exists()


@pytest.mark.parametrize("policy", [WritePolicy.COPY_ONLY, WritePolicy.IN_PLACE_WITH_BACKUP])
@pytest.mark.parametrize("sheet_name", ["Assistant Results", "assistant results"])
def test_generated_results_sheet_is_reused_in_any_policy(
    config: AppConfig, tmp_path: Path, policy: WritePolicy, sheet_name: str
) -> None:
    source = _results_source(
        tmp_path / "book.xlsx", sheet_name=sheet_name, generated=True
    )
    before = _sha256(source)

    outcome = write_execution_result(
        source,
        _audit(),
        config=config,
        policy=policy,
        value=IndependentValue(value=7),
    )

    if policy is WritePolicy.COPY_ONLY:
        assert _sha256(source) == before
    written = load_workbook(outcome.output_path)
    try:
        matches = [
            item
            for item in written.sheetnames
            if item.strip().casefold() == sheet_name.strip().casefold()
        ]
        assert matches == [sheet_name]
        assert tuple(
            written[sheet_name].cell(row=1, column=index).value
            for index in range(1, len(_RESULTS_HEADERS) + 1)
        ) == _RESULTS_HEADERS
        assert written[sheet_name].max_row == 2
        assert written["Notes"]["A1"].value == "KEEP"
        provenance = next(
            item
            for item in written.custom_doc_props.props
            if item.name == _RESULTS_HELPER_PROPERTY
        )
        assert provenance.value == _results_helper_provenance(sheet_name)
    finally:
        written.close()


def _seed_in_place_pivot(
    tmp_path: Path, config: AppConfig
) -> tuple[Path, PivotData]:
    source = _source(tmp_path / "book.xlsx")
    data = _data()
    artifact = _artifact(data, config, source, _sha256(source))
    write_execution_result(
        source,
        _audit(),
        config=config,
        policy=WritePolicy.IN_PLACE_WITH_BACKUP,
        pivot_data=data,
        pivot_artifact=artifact,
    )
    return source, data


def _forge_recipe_source_hash(
    recipe_path: Path, source_path: Path, forged_hash: str
) -> None:
    payload = json.loads(recipe_path.read_text(encoding="utf-8"))
    payload["source_hash"] = forged_hash
    recipe = PivotRecipe.model_validate(payload)
    artifact_payload = payload["artifact"]
    forged_artifact = PivotArtifact(
        sheet_name=artifact_payload["sheet_name"],
        anchor_cell=artifact_payload["anchor_cell"],
        recipe=recipe,
        row_count=artifact_payload["row_count"],
        column_count=artifact_payload["column_count"],
        cell_count=artifact_payload["cell_count"],
        recipe_path=artifact_payload["recipe_path"],
    )
    payload["recipe_hash"] = recipe.recipe_hash
    payload["artifact_hash"] = forged_artifact.artifact_hash
    recipe_path.write_text(
        json.dumps(payload, ensure_ascii=False, sort_keys=True, separators=(",", ":")),
        encoding="utf-8",
    )
    workbook = load_workbook(source_path)
    try:
        prop = next(
            item
            for item in workbook.custom_doc_props.props
            if item.name == _PIVOT_ARTIFACT_PROPERTY
        )
        prop.value = forged_artifact.artifact_hash
        workbook.save(source_path)
    finally:
        workbook.close()


def test_in_place_recipe_rejects_forged_source_hash(
    config: AppConfig, tmp_path: Path
) -> None:
    source, data = _seed_in_place_pivot(tmp_path, config)
    recipe_path = resolve_pivot_recipe_path(source, config)
    _forge_recipe_source_hash(recipe_path, source, "f" * 64)
    source_hash = _sha256(source)
    sidecar_before = recipe_path.read_bytes()

    with pytest.raises(ExecutionError, match="different source workbook"):
        write_execution_result(
            source,
            _audit(),
            config=config,
            policy=WritePolicy.IN_PLACE_WITH_BACKUP,
            pivot_data=data,
            pivot_artifact=_artifact(data, config, source, source_hash),
        )

    assert recipe_path.read_bytes() == sidecar_before
    assert _sha256(source) == source_hash
    assert not _pivot_transaction_path(recipe_path).exists()


def test_in_place_recipe_accepts_matching_source_hash(
    config: AppConfig, tmp_path: Path
) -> None:
    source, data = _seed_in_place_pivot(tmp_path, config)
    source_hash = _sha256(source)

    outcome = write_execution_result(
        source,
        _audit(),
        config=config,
        policy=WritePolicy.IN_PLACE_WITH_BACKUP,
        pivot_data=data,
        pivot_artifact=_artifact(data, config, source, source_hash),
    )

    assert outcome.pivot_written is True
    payload = json.loads(resolve_pivot_recipe_path(source, config).read_text())
    assert payload["source_hash"] == source_hash


def test_in_place_recipe_replaces_stale_pair_after_source_change(
    config: AppConfig, tmp_path: Path
) -> None:
    source, data = _seed_in_place_pivot(tmp_path, config)
    workbook = load_workbook(source)
    try:
        workbook["Employees"]["B2"] = "changed"
        workbook.save(source)
    finally:
        workbook.close()
    source_hash = _sha256(source)
    recipe_path = resolve_pivot_recipe_path(source, config)
    sidecar_before = recipe_path.read_bytes()

    outcome = write_execution_result(
        source,
        _audit(),
        config=config,
        policy=WritePolicy.IN_PLACE_WITH_BACKUP,
        pivot_data=data,
        pivot_artifact=_artifact(data, config, source, source_hash),
    )

    assert outcome.pivot_written is True
    assert recipe_path.read_bytes() != sidecar_before
    payload = json.loads(recipe_path.read_text(encoding="utf-8"))
    assert payload["source_hash"] == source_hash
    assert not _pivot_transaction_path(recipe_path).exists()


def test_corrupt_journal_recovery_keeps_wrong_source_hash_recipe(
    config: AppConfig, tmp_path: Path
) -> None:
    source, data = _seed_in_place_pivot(tmp_path, config)
    recipe_path = resolve_pivot_recipe_path(source, config)
    _forge_recipe_source_hash(recipe_path, source, "f" * 64)
    journal = _pivot_transaction_path(recipe_path)
    journal.write_text("not json", encoding="utf-8")
    source_hash = _sha256(source)
    sidecar_before = recipe_path.read_bytes()

    with pytest.raises(ExecutionError, match="different source workbook"):
        write_execution_result(
            source,
            _audit(),
            config=config,
            policy=WritePolicy.IN_PLACE_WITH_BACKUP,
            pivot_data=data,
            pivot_artifact=_artifact(data, config, source, source_hash),
        )

    assert recipe_path.read_bytes() == sidecar_before
    assert not journal.exists()
    assert any(
        ".corrupt" in item.name and "pivot.txn" in item.name
        for item in tmp_path.iterdir()
    )
