"""Developer CLI.

Commands:

* ``doctor``  - report capability and offline status as JSON.
* ``version`` - print the package version.
* ``schema``  - extract and print a workbook schema as JSON.
* ``train-intent``    - train and evaluate an intent model offline.
* ``evaluate-intent`` - re-score a persisted intent model.
* ``calibrate-confidence`` - fit the offline confidence calibration artefact.
* ``orchestrate`` - show the rules-first confidence decision for one query.
* ``run`` - run one query end-to-end against a workbook.

No command performs network access or model downloads.
"""

from __future__ import annotations

import argparse
import json
import sys
from typing import Any

from pydantic import ValidationError

from excel_assistant import __version__
from excel_assistant.config import load_config
from excel_assistant.errors import ExcelAssistantError
from excel_assistant.runtime.capabilities import detect_capabilities


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="excel-assistant",
        description="Offline-capable Excel assistant backend",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)
    subparsers.add_parser("doctor", help="report capability and offline status")
    subparsers.add_parser("version", help="print the package version")

    schema_parser = subparsers.add_parser(
        "schema",
        help="extract a workbook schema as JSON",
    )
    schema_parser.add_argument("workbook", help="path to an .xlsx or .xlsm file")
    schema_parser.add_argument(
        "--header-start",
        type=int,
        default=1,
        help="1-based first header row (default: 1)",
    )
    schema_parser.add_argument(
        "--header-rows",
        type=int,
        default=1,
        help="number of header rows (default: 1)",
    )
    schema_parser.add_argument(
        "--header-mode",
        choices=("single", "multi_row_flat", "multi_row_hierarchical"),
        default="single",
        help="header interpretation mode (default: single)",
    )
    schema_parser.add_argument(
        "--no-fill-forward",
        action="store_true",
        help="do not propagate merged header anchors to spanned cells",
    )
    schema_parser.add_argument(
        "--sample-limit",
        type=int,
        default=5,
        help="maximum sample values retained per column (default: 5)",
    )

    train_parser = subparsers.add_parser(
        "train-intent",
        help="train and evaluate an intent model offline",
    )
    train_parser.add_argument(
        "--model",
        choices=("tfidf", "embedding"),
        default="tfidf",
        help="model backend (default: tfidf)",
    )
    train_parser.add_argument(
        "--no-cv",
        action="store_true",
        help="skip stratified cross-validation",
    )
    train_parser.add_argument(
        "--no-persist",
        action="store_true",
        help="evaluate without writing model and report artefacts",
    )

    evaluate_parser = subparsers.add_parser(
        "evaluate-intent",
        help="re-score a persisted intent model on its test split",
    )
    evaluate_parser.add_argument(
        "--model",
        choices=("tfidf", "embedding"),
        default="tfidf",
        help="model backend (default: tfidf)",
    )
    evaluate_parser.add_argument(
        "--no-persist",
        action="store_true",
        help="report metrics without writing the evaluation report",
    )

    subparsers.add_parser(
        "calibrate-confidence",
        help="fit and persist the semantic confidence calibration artefact",
    )
    orchestrate_parser = subparsers.add_parser(
        "orchestrate",
        help="show the rules-first confidence decision for one query",
    )
    orchestrate_parser.add_argument("query", help="natural-language request")
    orchestrate_parser.add_argument(
        "--session-id", default="session", help="session identifier for the response"
    )

    run_parser = subparsers.add_parser(
        "run",
        help="run one query end-to-end against a workbook",
    )
    run_parser.add_argument("workbook", help="path to an .xlsx or .xlsm file")
    run_parser.add_argument("query", help="natural-language request")
    run_parser.add_argument(
        "--session-id", default="session", help="session identifier for the response"
    )
    run_parser.add_argument(
        "--write-policy",
        choices=("copy_only", "in_place_with_backup", "in_place"),
        default=None,
        help="override the configured write policy",
    )
    run_parser.add_argument("--header-start", type=int, default=1)
    run_parser.add_argument("--header-rows", type=int, default=1)
    run_parser.add_argument(
        "--header-mode",
        choices=("single", "multi_row_flat", "multi_row_hierarchical"),
        default="single",
    )
    run_parser.add_argument("--no-fill-forward", action="store_true")
    run_parser.add_argument("--sample-limit", type=int, default=5)
    run_parser.add_argument(
        "--interactive-clarify",
        action="store_true",
        help="answer an eligible clarification in this process using quick replies",
    )
    run_parser.add_argument(
        "--answer",
        default=None,
        help="server-provided quick-reply value to use with --interactive-clarify",
    )
    return parser


def _report_summary(report: Any) -> dict[str, Any]:
    payload = report.model_dump(mode="json")
    keys = (
        "model_kind",
        "dataset_hash",
        "config_hash",
        "seed",
        "example_count",
        "train_examples",
        "test_examples",
        "accuracy",
        "macro_f1",
        "weighted_f1",
        "cross_validation",
        "probe",
        "notes",
    )
    return {key: payload.get(key) for key in keys}


def _run_descriptor(response: Any) -> Any | None:
    """Read a CP5 descriptor without exposing or extending the CLI protocol."""

    from excel_assistant.schemas.dialogue import ResumeDescriptor

    context = response.data.get("context")
    if not isinstance(context, dict):
        return None
    descriptor = context.get("resume")
    if not isinstance(descriptor, dict):
        return None
    try:
        return ResumeDescriptor.model_validate(dict(descriptor))
    except (TypeError, ValueError):
        return None


def _choose_quick_reply(response: Any, supplied: str | None) -> str | None:
    """Select only an exact server-provided quick-reply value."""

    values = [reply.value for reply in response.quick_replies]
    if supplied is not None:
        if supplied not in values:
            raise ValueError(f"answer must be one of: {', '.join(values)}")
        return supplied

    print(json.dumps({
        "message": response.message,
        "quick_replies": [
            {"label": reply.label, "value": reply.value}
            for reply in response.quick_replies
        ],
    }, indent=2, ensure_ascii=False), file=sys.stderr)
    try:
        choice = input("Quick-reply value (blank cancels): ").strip()
    except (EOFError, KeyboardInterrupt):
        return None
    if not choice:
        return None
    if choice not in values:
        raise ValueError(f"answer must be one of: {', '.join(values)}")
    return choice


def _print_run_response(response: Any) -> None:
    """Print a response envelope with token-like fields redacted."""

    from excel_assistant.schemas.api import redacted_response_payload

    print(
        json.dumps(redacted_response_payload(response), indent=2, ensure_ascii=False)
    )


def main(argv: list[str] | None = None) -> int:
    args = _build_parser().parse_args(argv)

    if args.command == "version":
        print(__version__)
        return 0

    if args.command == "doctor":
        config = load_config()
        report = detect_capabilities(config)
        print(json.dumps(report.to_dict(), indent=2, ensure_ascii=False))
        return 0

    if args.command == "schema":
        from excel_assistant.schemas.workbook import HeaderConfig, HeaderMode
        from excel_assistant.workbook import load_workbook_schema

        if args.sample_limit < 1:
            print(
                json.dumps(
                    {
                        "code": "validation_error",
                        "message": "sample_limit must be at least 1",
                    },
                    indent=2,
                    ensure_ascii=False,
                )
            )
            return 2
        try:
            header_config = HeaderConfig(
                start_row=args.header_start,
                row_count=args.header_rows,
                mode=HeaderMode(args.header_mode),
                fill_forward_merged=not args.no_fill_forward,
            )
            schema = load_workbook_schema(
                args.workbook,
                header_config=header_config,
                sample_limit=args.sample_limit,
            )
        except (ExcelAssistantError, ValidationError) as exc:
            payload = (
                exc.to_dict()
                if isinstance(exc, ExcelAssistantError)
                else {"code": "validation_error", "message": str(exc)}
            )
            print(json.dumps(payload, indent=2, ensure_ascii=False))
            return 2
        print(json.dumps(schema.model_dump(mode="json"), indent=2, ensure_ascii=False))
        return 0

    if args.command in {"train-intent", "evaluate-intent"}:
        from excel_assistant.training.artifacts import report_path
        from excel_assistant.training.evaluation import (
            evaluate_embedding_artifact,
            evaluate_tfidf_artifact,
            train_embedding_intent_model,
            train_tfidf_intent_model,
        )

        config = load_config()
        try:
            if args.command == "train-intent":
                trainer = (
                    train_embedding_intent_model
                    if args.model == "embedding"
                    else train_tfidf_intent_model
                )
                outcome = trainer(
                    config,
                    run_cross_validation=not args.no_cv,
                    persist=not args.no_persist,
                )
                report = outcome.report
                model_file = outcome.model_file
                report_file = outcome.report_file
            else:
                evaluator = (
                    evaluate_embedding_artifact
                    if args.model == "embedding"
                    else evaluate_tfidf_artifact
                )
                report = evaluator(
                    config,
                    persist=not args.no_persist,
                )
                model_file = None
                report_file = (
                    report_path(config, report.model_kind)
                    if not args.no_persist
                    else None
                )
        except (ExcelAssistantError, ValidationError) as exc:
            payload = (
                exc.to_dict()
                if isinstance(exc, ExcelAssistantError)
                else {"code": "validation_error", "message": str(exc)}
            )
            print(json.dumps(payload, indent=2, ensure_ascii=False))
            return 2

        payload = _report_summary(report)
        payload["model_file"] = str(model_file) if model_file else None
        payload["report_file"] = str(report_file) if report_file else None
        print(json.dumps(payload, indent=2, ensure_ascii=False))
        return 0

    if args.command == "calibrate-confidence":
        from excel_assistant.confidence import (
            build_calibration_profile,
            write_calibration_bundle,
        )
        from excel_assistant.schemas.confidence import CalibrationBundle
        from excel_assistant.schemas.training import ModelKind
        from excel_assistant.training.artifacts import model_path
        from excel_assistant.training.classifier import (
            EmbeddingIntentModel,
            TfidfIntentModel,
            sentence_transformer_embedder,
        )
        from excel_assistant.training.dataset import (
            IntentDataset,
            dataset_path,
            load_intent_dataset,
            probe_dataset_path,
            stratified_split,
        )

        config = load_config()
        try:
            dataset = IntentDataset(
                load_intent_dataset(
                    dataset_path(config), require_all_labels=True
                )
            )
            probe = IntentDataset(
                load_intent_dataset(
                    probe_dataset_path(config), require_all_labels=True
                )
            )
            _, holdout = stratified_split(
                dataset,
                test_size=config.training.test_size,
                seed=config.training.seed,
            )
            profiles: dict[ModelKind, Any] = {}
            calibrated_kinds = (
                ModelKind.TFIDF_LOGISTIC_REGRESSION,
                ModelKind.EMBEDDING_LOGISTIC_REGRESSION,
            )
            for kind in calibrated_kinds:
                path = model_path(config, kind)
                if kind is ModelKind.TFIDF_LOGISTIC_REGRESSION:
                    model: Any = TfidfIntentModel.load(path)
                else:
                    model = EmbeddingIntentModel.load(
                        path,
                        embedder=sentence_transformer_embedder(config),
                        config=config,
                    )
                profiles[kind] = build_calibration_profile(
                    config=config,
                    model=model,
                    model_kind=kind,
                    holdout_examples=holdout,
                    probe_examples=probe.examples,
                    dataset_hash=dataset.fingerprint,
                    model_file=path,
                )
            bundle = CalibrationBundle(
                bundle_version=1,
                profiles=profiles,
                notes=(
                    "temperature fitted on the deterministic held-out split",
                    "probe set is disjoint and used only for policy evidence",
                ),
            )
            written = write_calibration_bundle(config, bundle)
        except (ExcelAssistantError, ValidationError) as exc:
            payload = (
                exc.to_dict()
                if isinstance(exc, ExcelAssistantError)
                else {"code": "validation_error", "message": str(exc)}
            )
            print(json.dumps(payload, indent=2, ensure_ascii=False))
            return 2

        summary = {
            "calibration_file": str(written),
            "profiles": {
                kind.value: {
                    "temperature": profile.temperature,
                    "raw_probe_ece": profile.raw_probe.ece,
                    "calibrated_probe_ece": profile.calibrated_probe.ece,
                    "high_band_probe_accuracy": profile.high_band_probe_accuracy,
                    "high_band_probe_coverage": profile.high_band_probe_coverage,
                }
                for kind, profile in profiles.items()
            },
        }
        print(json.dumps(summary, indent=2, ensure_ascii=False))
        return 0

    if args.command == "orchestrate":
        from excel_assistant.confidence import (
            ConfidenceOrchestrator,
            SemanticFallback,
            to_assistant_response,
        )

        config = load_config()
        predictor = SemanticFallback(config) if config.orchestration.semantic_enabled else None
        decision = ConfidenceOrchestrator(config, predictor=predictor).orchestrate(
            args.query
        )
        payload = {
            "decision": decision.decision.value,
            "band": decision.band.value,
            "source": decision.source.value,
            "intent": decision.result.intent.value,
            "reasons": list(decision.reasons),
            "warnings": list(decision.result.warnings),
            "confidence": decision.confidence.model_dump(mode="json"),
            "model_prediction": (
                decision.model_prediction.model_dump(mode="json")
                if decision.model_prediction is not None
                else None
            ),
            "response": to_assistant_response(
                decision, session_id=args.session_id, config=config
            ).model_dump(mode="json"),
        }
        print(json.dumps(payload, indent=2, ensure_ascii=False))
        return 0

    if args.command == "run":
        from excel_assistant.pipeline import run_query
        from excel_assistant.schemas.api import ResponseStatus
        from excel_assistant.schemas.workbook import HeaderConfig, HeaderMode

        if args.sample_limit < 1:
            print(
                json.dumps(
                    {
                        "code": "validation_error",
                        "message": "sample_limit must be at least 1",
                    },
                    indent=2,
                    ensure_ascii=False,
                )
            )
            return 2

        try:
            header_config = HeaderConfig(
                start_row=args.header_start,
                row_count=args.header_rows,
                mode=HeaderMode(args.header_mode),
                fill_forward_merged=not args.no_fill_forward,
            )
        except (ValidationError, ValueError) as exc:
            print(
                json.dumps(
                    {
                        "code": "validation_error",
                        "message": str(exc),
                    },
                    indent=2,
                    ensure_ascii=False,
                )
            )
            return 2

        kwargs: dict[str, Any] = {
            "session_id": args.session_id,
            "write_policy": args.write_policy,
            "header_config": header_config,
            "sample_limit": args.sample_limit,
        }
        resume_store = None
        binding_id = None
        if args.interactive_clarify:
            import secrets

            from excel_assistant.resume_store import ResumeStore

            resume_store = ResumeStore()
            binding_id = f"cli-{secrets.token_hex(8)}"
            active_config = load_config()
            kwargs.update(
                config=active_config,
                resume_store=resume_store,
                binding_id=binding_id,
            )

        response = run_query(args.query, args.workbook, **kwargs)
        if (
            args.interactive_clarify
            and response.status is ResponseStatus.CLARIFICATION_REQUIRED
        ):
            descriptor = _run_descriptor(response)
            if (
                descriptor is not None
                and not descriptor.allow_free_text
                and response.quick_replies
            ):
                try:
                    value = _choose_quick_reply(response, args.answer)
                except ValueError as exc:
                    print(
                        json.dumps(
                            {"code": "validation_error", "message": str(exc)},
                            indent=2,
                            ensure_ascii=False,
                        )
                    )
                    return 2
                if value is None or value == "cancel":
                    print(
                        json.dumps(
                            {
                                "cancelled": True,
                                "message": (
                                    "Clarification cancelled. The initial query ran, "
                                    "but no follow-up resume or workbook commit "
                                    "was performed."
                                ),
                            },
                            indent=2,
                            ensure_ascii=False,
                        )
                    )
                    return 0

                from excel_assistant.schemas.dialogue import ClarificationAnswer

                answer = ClarificationAnswer(
                    session_id=descriptor.session_id,
                    pending_id=descriptor.pending_id,
                    token=descriptor.token,
                    value=value,
                    source="quick_reply",
                    binding_id=descriptor.binding_id,
                )
                response = run_query(
                    args.query,
                    args.workbook,
                    clarification_answer=answer,
                    **kwargs,
                )

        _print_run_response(response)
        return 2 if response.status is ResponseStatus.ERROR else 0

    return 1  # pragma: no cover - argparse enforces known commands


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
