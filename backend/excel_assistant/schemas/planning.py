"""Planning outcome and validated-plan hand-off contracts (Step 6).

A planning outcome is deliberately separate from :class:`OperationPlan`. The
plan contains only executable AST nodes; the outcome carries the non-executable
evidence that must remain visible to callers, such as Step 3 warnings and column
resolution traces.

``PlanningOutcome.plan`` is an opaque :class:`ValidatedPlan` token, not a raw
AST. Only :func:`~excel_assistant.planning.validation.validate_plan` can issue
the token; execution entry points must obtain it through
:func:`require_validated_plan` and never accept a bare ``OperationPlan``.
"""

from __future__ import annotations

from enum import StrEnum
from typing import TYPE_CHECKING, Any, Protocol

from pydantic import (
    BaseModel,
    ConfigDict,
    Field,
    computed_field,
    field_serializer,
    model_validator,
)

from excel_assistant.errors import PlanningError
from excel_assistant.schemas.nlu import ResolutionTrace
from excel_assistant.schemas.plan import (
    NodeKind,
    OperationPlan,
    PlanNode,
    canonical_digest,
)

if TYPE_CHECKING:  # pragma: no cover - typing only
    from excel_assistant.config import AppConfig
    from excel_assistant.schemas.workbook import WorkbookSchema


class PlanStatus(StrEnum):
    PLANNED = "planned"
    REJECTED = "rejected"


class PlanRejectionReason(StrEnum):
    DECISION_NOT_PROCEED = "decision-not-proceed"
    SEMANTIC_ORIGIN = "semantic-origin"
    BLOCKED_EVIDENCE = "blocked-evidence"
    UNSUPPORTED_INTENT = "unsupported-intent"
    MISSING_PARAMETER = "missing-parameter"
    AMBIGUOUS_FIELD = "ambiguous-field"
    UNRESOLVED_FIELD = "unresolved-field"
    INVALID_FIELD_TYPE = "invalid-field-type"
    INVALID_OPERATOR = "invalid-operator"
    INVALID_VALUE = "invalid-value"
    INVALID_PLAN = "invalid-plan"
    UNVALIDATED_TOKEN = "unvalidated-token"
    PHASE_GATED = "phase-gated"
    FORMULA_COMPATIBILITY = "formula-compatibility"
    UNRELIABLE_SCHEMA = "unreliable-schema"


#: Module-private capability token. Python cannot make construction truly
#: impossible, but an external caller has no legitimate way to obtain this
#: object short of importing a private name. The public API is ``issue``.
_VALIDATION_TOKEN: object = object()

#: Private proof attached only by ``validate_plan()``. A token created through
#: the generic ``issue`` classmethod is deliberately unproven and is rejected by
#: Step 7 execution entry points.
_VALIDATION_PROOF: object = object()


class ValidatedPlan:
    """Frozen, opaque proof that an ``OperationPlan`` passed the validation gate.

    Instances are issued by ``validate_plan()`` via :meth:`issue`. The wrapped
    AST is immutable (:class:`OperationPlan` is a frozen Pydantic model), and
    read-only AST access is delegated so existing callers can use the token as
    a drop-in for the plan without receiving an unvalidated object.

    The context fingerprints bind the token to the config and workbook schema
    used at validation time; ``plan_hash`` is the AST content hash and
    ``content_fingerprint`` covers the full serialized plan envelope.
    """

    __slots__ = (
        "_plan",
        "_config_fingerprint",
        "_schema_fingerprint",
        "_plan_hash",
        "_content_fingerprint",
        "_workbook_hash",
        "_validation_proof",
    )

    def __init__(
        self,
        *,
        issuer: object | None = None,
        plan: OperationPlan,
        config_fingerprint: str,
        schema_fingerprint: str,
        plan_hash: str,
        content_fingerprint: str,
        workbook_hash: str | None = None,
        validation_proof: object | None = None,
    ) -> None:
        if issuer is not _VALIDATION_TOKEN:
            raise TypeError(
                "ValidatedPlan is opaque and can only be issued by "
                "validate_plan(plan, config, schema); a raw OperationPlan is "
                "not validation proof"
            )
        if not isinstance(plan, OperationPlan):
            raise TypeError("ValidatedPlan requires an OperationPlan")
        object.__setattr__(self, "_plan", plan)
        object.__setattr__(self, "_config_fingerprint", config_fingerprint)
        object.__setattr__(self, "_schema_fingerprint", schema_fingerprint)
        object.__setattr__(self, "_plan_hash", plan_hash)
        object.__setattr__(self, "_content_fingerprint", content_fingerprint)
        object.__setattr__(self, "_workbook_hash", workbook_hash)
        object.__setattr__(self, "_validation_proof", validation_proof)

    def __setattr__(self, name: str, value: object) -> None:
        raise AttributeError("ValidatedPlan is immutable")

    def __delattr__(self, name: str) -> None:
        raise AttributeError("ValidatedPlan is immutable")

    @classmethod
    def issue(
        cls,
        plan: OperationPlan,
        *,
        config: AppConfig,
        schema: WorkbookSchema,
        validation_proof: object | None = None,
    ) -> "ValidatedPlan":
        """Create a token envelope; validation proof is supplied by the validator.

        This classmethod is an internal construction primitive. Execution must
        use :func:`require_validation_issued_plan`, which rejects tokens without
        the private proof issued by ``validate_plan()``.
        """

        if not isinstance(plan, OperationPlan):
            raise TypeError("validate_plan must issue tokens for an OperationPlan")
        try:
            config_payload = config.model_dump(mode="json", exclude={"paths"})
            schema_payload = schema.model_dump(
                mode="json", exclude={"path", "created_at"}
            )
            workbook_hash = schema.workbook_hash
        except AttributeError as exc:  # pragma: no cover - typed callers only
            raise TypeError(
                "ValidatedPlan.issue requires an AppConfig and a WorkbookSchema"
            ) from exc
        return cls(
            issuer=_VALIDATION_TOKEN,
            plan=plan,
            config_fingerprint=canonical_digest(config_payload),
            schema_fingerprint=canonical_digest(schema_payload),
            plan_hash=plan.content_hash(),
            content_fingerprint=canonical_digest(
                plan.model_dump(mode="json"), ensure_ascii=False
            ),
            workbook_hash=workbook_hash,
            validation_proof=validation_proof,
        )

    # -- validated context -------------------------------------------------
    @property
    def config_fingerprint(self) -> str:
        return self._config_fingerprint

    @property
    def schema_fingerprint(self) -> str:
        return self._schema_fingerprint

    @property
    def plan_hash(self) -> str:
        """SHA-256 of the canonical executable AST (query-independent)."""

        return self._plan_hash

    @property
    def content_fingerprint(self) -> str:
        """SHA-256 of the full serialized plan envelope, including query."""

        return self._content_fingerprint

    @property
    def workbook_hash(self) -> str | None:
        return self._workbook_hash

    @property
    def is_validation_issued(self) -> bool:
        """Whether this token was issued by the real validation gate."""

        return self._validation_proof is _VALIDATION_PROOF

    # -- read-only AST facade ---------------------------------------------
    @property
    def plan(self) -> OperationPlan:
        """The immutable raw ``OperationPlan``; never a mutable copy."""

        return self._plan

    @property
    def operation_plan(self) -> OperationPlan:
        """Alias of :attr:`plan` for consumers that want to be explicit."""

        return self._plan

    @property
    def nodes(self) -> tuple[PlanNode, ...]:
        return self._plan.nodes

    @property
    def schema_version(self) -> int:
        return self._plan.schema_version

    @property
    def plan_id(self) -> str:
        return self._plan.plan_id

    @property
    def query(self) -> str:
        return self._plan.query

    def node(self, node_id: str) -> PlanNode | None:
        return self._plan.node(node_id)

    def node_kinds(self) -> tuple[NodeKind, ...]:
        return self._plan.node_kinds()

    def required_phase(self) -> int:
        return self._plan.required_phase()

    def content_hash(self) -> str:
        """Alias of :attr:`plan_hash` for AST-hash callers."""

        return self._plan_hash

    def as_dict(self) -> dict[str, object]:
        """Serializable diagnostic view; not a re-issue path for the token."""

        return {
            "plan": self._plan.model_dump(mode="json"),
            "plan_id": self._plan.plan_id,
            "plan_hash": self.plan_hash,
            "content_fingerprint": self.content_fingerprint,
            "config_fingerprint": self.config_fingerprint,
            "schema_fingerprint": self.schema_fingerprint,
            "workbook_hash": self.workbook_hash,
        }

    def __eq__(self, other: object) -> bool:
        if not isinstance(other, ValidatedPlan):
            return NotImplemented
        return (
            self._plan == other._plan
            and self._plan_hash == other._plan_hash
            and self._content_fingerprint == other._content_fingerprint
            and self._config_fingerprint == other._config_fingerprint
            and self._schema_fingerprint == other._schema_fingerprint
        )

    def __hash__(self) -> int:
        return hash(
            (
                self._plan,
                self._plan_hash,
                self._content_fingerprint,
                self._config_fingerprint,
                self._schema_fingerprint,
            )
        )

    def __repr__(self) -> str:  # pragma: no cover - diagnostic only
        return (
            f"ValidatedPlan(plan_id={self.plan_id!r}, "
            f"plan_hash={self.plan_hash[:12]!r})"
        )


def _issue_validated_plan(
    plan: OperationPlan,
    *,
    config: AppConfig,
    schema: WorkbookSchema,
) -> ValidatedPlan:
    """Private issuance path used only by ``validate_plan()``."""

    return ValidatedPlan.issue(
        plan,
        config=config,
        schema=schema,
        validation_proof=_VALIDATION_PROOF,
    )


class ValidatedPlanBoundary(Protocol):
    """Structural view execution entry points should declare.

    This protocol exists for type annotations and documentation only. Runtime
    admission is performed by :func:`require_validated_plan`, which uses an
    exact type check so a raw ``OperationPlan`` or a look-alike object cannot
    pass as validation proof.
    """

    @property
    def plan(self) -> OperationPlan: ...

    @property
    def plan_hash(self) -> str: ...

    @property
    def config_fingerprint(self) -> str: ...

    @property
    def schema_fingerprint(self) -> str: ...


def require_validated_plan(value: object) -> ValidatedPlan:
    """Return ``value`` only when it is a ``ValidatedPlan`` token (type check).

    Step 7 also calls :func:`require_validation_issued_plan` to prove issuance
    by ``validate_plan()``. Raw
    :class:`OperationPlan` objects, serialized payloads, ``dict`` objects and
    structural look-alikes are all rejected with a typed ``PlanningError``
    (reason ``invalid-plan``); there is no silent re-validation or coercion
    path here.
    """

    if not isinstance(value, ValidatedPlan):
        raise PlanningError(
            "execution requires a validated plan issued by validate_plan(); "
            "a raw OperationPlan is not accepted at this boundary",
            details={"reason": PlanRejectionReason.INVALID_PLAN.value},
        )
    return value


def require_validation_issued_plan(value: object) -> ValidatedPlan:
    """Admit only a token proved to have come from the validation gate.

    This is the Step 7 admission gate. It preserves the Step 6 type check and
    additionally rejects generic ``ValidatedPlan.issue()`` tokens that carry no
    validation proof.
    """

    validated = require_validated_plan(value)
    if not validated.is_validation_issued:
        raise PlanningError(
            "execution requires a token issued by validate_plan(); this "
            "ValidatedPlan was created without validation proof",
            details={"reason": PlanRejectionReason.UNVALIDATED_TOKEN.value},
        )
    return validated


def validated_plan_from_outcome(outcome: "PlanningOutcome") -> ValidatedPlan:
    """Admit a planned outcome's token to an execution boundary."""

    if outcome.status is not PlanStatus.PLANNED or outcome.plan is None:
        raise PlanningError(
            "only a PLANNED outcome carries a validated plan",
            details={"reason": PlanRejectionReason.INVALID_PLAN.value},
        )
    return require_validated_plan(outcome.plan)


class PlanningOutcome(BaseModel):
    """Result of a pure planning attempt; never an execution instruction."""

    model_config = ConfigDict(frozen=True, arbitrary_types_allowed=True)

    status: PlanStatus
    plan: ValidatedPlan | None = None
    rejection: PlanRejectionReason | None = None
    reasons: tuple[str, ...] = ()
    warnings: tuple[str, ...] = ()
    traces: tuple[ResolutionTrace, ...] = ()
    details: dict[str, Any] = Field(default_factory=dict)
    workbook_hash: str | None = None

    @computed_field  # type: ignore[prop-decorator]
    @property
    def plan_hash(self) -> str | None:
        return self.plan.plan_hash if self.plan is not None else None

    @property
    def operation_plan(self) -> OperationPlan | None:
        """Read-only raw AST convenience; ``None`` for rejected outcomes."""

        return self.plan.plan if self.plan is not None else None

    @field_serializer("plan", when_used="json")
    def _serialize_plan(self, value: ValidatedPlan | None) -> dict[str, object] | None:
        return value.as_dict() if value is not None else None

    @model_validator(mode="after")
    def _check_status(self) -> "PlanningOutcome":
        if self.status is PlanStatus.PLANNED:
            if self.plan is None:
                raise ValueError("a planned outcome requires a plan")
            if self.rejection is not None:
                raise ValueError("a planned outcome cannot carry a rejection reason")
        else:
            if self.plan is not None:
                raise ValueError("a rejected outcome cannot carry a plan")
            if self.rejection is None:
                raise ValueError("a rejected outcome requires a rejection reason")
            if not self.reasons:
                raise ValueError("a rejected outcome requires explanatory reasons")
        return self

    def to_error_payload(self) -> dict[str, Any]:
        """Stable diagnostic payload without executable content."""

        return {
            "status": self.status.value,
            "rejection": self.rejection.value if self.rejection else None,
            "reasons": list(self.reasons),
            "warnings": list(self.warnings),
            "details": dict(self.details),
        }


__all__ = [
    "PlanRejectionReason",
    "PlanStatus",
    "PlanningOutcome",
    "ValidatedPlan",
    "ValidatedPlanBoundary",
    "require_validation_issued_plan",
    "require_validated_plan",
    "validated_plan_from_outcome",
]
