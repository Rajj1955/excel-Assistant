"""Deterministic workbook-aware field resolution (Step 6).

Resolution consumes already-extracted NLU entities and workbook metadata. It
never re-reads the natural-language query and never chooses a candidate merely
because it is first in sheet order. Ties at the same resolution stage are
ambiguities and are reported with all candidates.
"""

from __future__ import annotations

from difflib import SequenceMatcher

from excel_assistant.config import AppConfig
from excel_assistant.normalization import (
    canonical_header_key,
    normalize_header,
    normalize_header_path,
)
from excel_assistant.planning.errors import planning_error
from excel_assistant.schemas.nlu import (
    CandidateMatch,
    DetectedEntity,
    EntityKind,
    ResolutionStage,
    ResolutionTrace,
    ResolvedEntity,
)
from excel_assistant.schemas.plan import FieldRef
from excel_assistant.schemas.planning import PlanRejectionReason
from excel_assistant.schemas.workbook import ColumnMeta, WorkbookSchema

_STAGE_ORDER = (
    ResolutionStage.EXACT,
    ResolutionStage.NORMALIZED,
    ResolutionStage.ALIAS,
    ResolutionStage.FUZZY,
)
_STAGE_SCORE = {
    ResolutionStage.EXACT: 1.0,
    ResolutionStage.NORMALIZED: 0.98,
    ResolutionStage.ALIAS: 0.95,
}


def _entity_text(entity: DetectedEntity) -> str:
    value = entity.value
    if isinstance(value, str) and value.strip():
        return value.strip()
    return entity.raw_text.strip()


def _column_ref(column: ColumnMeta) -> FieldRef:
    return FieldRef(key=column.key, sheet=column.sheet, header=column.header_original)


def _candidate(
    column: ColumnMeta, stage: ResolutionStage, score: float, *, reason: str
) -> CandidateMatch:
    return CandidateMatch(
        key=column.key,
        qualified_name=column.qualified_name,
        score=max(0.0, min(1.0, score)),
        stage=stage,
        accepted=False,
        reason=reason,
    )


class FieldResolver:
    """Resolve one detected column entity to a structural ``FieldRef``."""

    def __init__(
        self,
        config: AppConfig,
        schema: WorkbookSchema,
        *,
        preferred_sheet: str | None = None,
        resolutions: tuple[ResolvedEntity, ...] = (),
    ) -> None:
        self.config = config
        self.schema = schema
        self.preferred_sheet = preferred_sheet
        self.resolutions = resolutions
        self._traces: list[ResolutionTrace] = []

    @property
    def traces(self) -> tuple[ResolutionTrace, ...]:
        return tuple(self._traces)

    def resolve(self, entity: DetectedEntity) -> FieldRef:
        if entity.kind not in (EntityKind.COLUMN, EntityKind.UNKNOWN):
            raise planning_error(
                PlanRejectionReason.UNRESOLVED_FIELD,
                f"entity {entity.raw_text!r} is not a column reference",
                target=entity.raw_text,
                kind=entity.kind.value,
            )
        target = _entity_text(entity)
        if not target:
            raise planning_error(
                PlanRejectionReason.MISSING_PARAMETER,
                "a field reference has no usable text",
                target=entity.raw_text,
            )
        if entity.confidence < self.config.confidence.entity_threshold:
            raise planning_error(
                PlanRejectionReason.UNRESOLVED_FIELD,
                f"field reference {target!r} is below the entity confidence gate",
                target=target,
                confidence=entity.confidence,
            )

        previous = self._from_prior_resolution(entity, target)
        if previous is not None:
            return previous

        pool = self._pool()
        matches = self._collect(target, pool)
        if not matches:
            self._record(target, (), False, notes=("no candidate matched",))
            raise planning_error(
                PlanRejectionReason.UNRESOLVED_FIELD,
                f"field {target!r} did not resolve against the workbook schema",
                target=target,
                sheet=self.preferred_sheet,
            )

        best_stage = min(matches, key=lambda item: _STAGE_ORDER.index(item[0]))
        stage = best_stage[0]
        tied = sorted(
            (item for item in matches if item[0] is stage),
            key=lambda item: (-item[1], item[2].key),
        )
        candidate_count = len(tied)
        candidates = tuple(
            _candidate(column, item_stage, score, reason=reason)
            for item_stage, score, column, reason in tied[
                : self.config.planning.max_candidates
            ]
        )
        if candidate_count > 1:
            self._record(
                target,
                candidates,
                True,
                notes=(
                    f"ambiguous at {stage.value} stage",
                    f"{candidate_count} matching column(s)",
                ),
            )
            raise planning_error(
                PlanRejectionReason.AMBIGUOUS_FIELD,
                f"field {target!r} matches multiple columns",
                target=target,
                stage=stage.value,
                candidate_count=candidate_count,
                candidates=[candidate.key for candidate in candidates],
            )

        chosen = tied[0][2]
        accepted = candidates[0].model_copy(update={"accepted": True})
        self._record(
            target,
            (accepted,),
            False,
            notes=(f"selected at {stage.value} stage",),
        )
        return _column_ref(chosen)

    def _from_prior_resolution(
        self, entity: DetectedEntity, target: str
    ) -> FieldRef | None:
        for resolved in self.resolutions:
            if resolved.entity != entity:
                continue
            column = self.schema.column_by_key(resolved.key)
            if column is None:
                raise planning_error(
                    PlanRejectionReason.UNRESOLVED_FIELD,
                    f"prior resolution key {resolved.key!r} is not in this workbook",
                    target=target,
                    key=resolved.key,
                )
            if self.preferred_sheet and column.sheet != self.preferred_sheet:
                raise planning_error(
                    PlanRejectionReason.UNRESOLVED_FIELD,
                    f"prior resolution {resolved.key!r} is outside {self.preferred_sheet!r}",
                    target=target,
                    key=resolved.key,
                )
            accepted = _candidate(column, resolved.stage, resolved.score, reason="prior")
            self._record(
                target,
                (accepted.model_copy(update={"accepted": True}),),
                False,
                notes=("accepted existing Step 3 resolution",),
            )
            return _column_ref(column)
        return None

    def _pool(self) -> tuple[ColumnMeta, ...]:
        columns = tuple(self.schema.iter_columns())
        if self.preferred_sheet is None:
            return columns
        return tuple(column for column in columns if column.sheet == self.preferred_sheet)

    def _qualified_name(self, target: str) -> tuple[str | None, str]:
        lowered = target.casefold()
        for sheet in self.schema.sheets:
            for separator in ("!", "."):
                prefix = f"{sheet.name.casefold()}{separator}"
                if lowered.startswith(prefix):
                    return sheet.name, target[len(prefix) :].strip()
        return None, target

    def _collect(
        self, target: str, pool: tuple[ColumnMeta, ...]
    ) -> list[tuple[ResolutionStage, float, ColumnMeta, str]]:
        found: list[tuple[ResolutionStage, float, ColumnMeta, str]] = []

        structural = [
            column
            for column in pool
            if target.casefold() == column.key.casefold()
            or target.casefold() == f"{self.schema.workbook_id}:{column.key}".casefold()
        ]
        found.extend(
            (ResolutionStage.EXACT, 1.0, column, "structural key")
            for column in structural
        )
        if found:
            return found

        sheet_hint, bare = self._qualified_name(target)
        if sheet_hint and (
            self.preferred_sheet is None
            or sheet_hint.casefold() == self.preferred_sheet.casefold()
        ):
            structural_bare = [
                column
                for column in pool
                if bare.casefold() == f"{column.sheet}!{column.column_letter}".casefold()
            ]
            found.extend(
                (ResolutionStage.EXACT, 1.0, column, "sheet-qualified key")
                for column in structural_bare
            )
            if found:
                return found

        bare_key = canonical_header_key(bare)
        normalized = [
            column
            for column in pool
            if column.header_key == bare_key
            or normalize_header(column.header_original) == normalize_header(bare)
        ]
        found.extend(
            (ResolutionStage.NORMALIZED, _STAGE_SCORE[ResolutionStage.NORMALIZED], column, "normalized header")
            for column in normalized
        )
        if found:
            return found

        alias_key = self._alias_key(bare)
        alias = [column for column in pool if column.header_key == alias_key]
        found.extend(
            (ResolutionStage.ALIAS, _STAGE_SCORE[ResolutionStage.ALIAS], column, "alias header")
            for column in alias
        )
        if found:
            return found

        wanted = normalize_header(bare)
        for column in pool:
            labels = {
                normalize_header(column.header_original),
                normalize_header_path(column.header_path),
                column.header_key,
            }
            score = max(
                (SequenceMatcher(None, wanted, label).ratio() for label in labels if label),
                default=0.0,
            )
            if score >= self.config.planning.fuzzy_threshold:
                found.append((ResolutionStage.FUZZY, score, column, "fuzzy header"))
        return found

    def _alias_key(self, text: str) -> str:
        tokens = normalize_header(text).split()
        expanded = []
        for token in tokens:
            expanded.append(self.config.aliases.get(token, token))
        return canonical_header_key(" ".join(expanded))

    def _record(
        self,
        target: str,
        candidates: tuple[object, ...],
        ambiguity: bool,
        *,
        notes: tuple[str, ...],
    ) -> None:
        self._traces.append(
            ResolutionTrace(
                target_text=target,
                selected_key=(
                    candidates[0].key if len(candidates) == 1 and not ambiguity else None
                ),
                stage=candidates[0].stage if candidates else None,
                candidates=tuple(candidates),  # type: ignore[arg-type]
                ambiguity=ambiguity,
                notes=notes,
            )
        )


def resolve_column(
    entity: DetectedEntity,
    schema: WorkbookSchema,
    config: AppConfig,
    *,
    preferred_sheet: str | None = None,
    resolutions: tuple[ResolvedEntity, ...] = (),
) -> FieldRef:
    """Convenience wrapper for one-shot resolution."""

    return FieldResolver(
        config,
        schema,
        preferred_sheet=preferred_sheet,
        resolutions=resolutions,
    ).resolve(entity)


def field_ref_for_column(column: ColumnMeta) -> FieldRef:
    """Build a structural field reference without fuzzy matching."""

    return _column_ref(column)


__all__ = ["FieldResolver", "field_ref_for_column", "resolve_column"]
