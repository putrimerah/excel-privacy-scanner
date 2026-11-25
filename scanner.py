#!/usr/bin/env python3
"""Local-only command-line interface for Excel privacy scanning and sanitization."""

from __future__ import annotations

import argparse
from collections.abc import Sequence
from dataclasses import replace
import json
from pathlib import Path
import sys
import warnings


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="scanner.py",
        description="Inspect or explicitly sanitize an Excel workbook locally without uploads.",
    )
    subcommands = parser.add_subparsers(dest="command", required=True)

    scan_parser = subcommands.add_parser("scan", help="scan a supported OOXML workbook without modifying it")
    scan_parser.add_argument("--input", required=True, help="local .xlsx, .xlsm, .xltx, or .xltm workbook")
    scan_parser.add_argument(
        "--output",
        help="local report directory, .json path, or .md path; defaults beside the input workbook",
    )

    sanitize_parser = subcommands.add_parser(
        "sanitize",
        help="create a separate sanitized copy using an explicitly approved local policy",
    )
    sanitize_parser.add_argument("--input", required=True, help="local source workbook; it is never modified")
    sanitize_policy = sanitize_parser.add_mutually_exclusive_group(required=True)
    sanitize_policy.add_argument("--policy", help="local approved JSON sanitization policy")
    sanitize_policy.add_argument(
        "--use-conservative-policy",
        action="store_true",
        help="explicitly use the built-in conservative policy; manual review remains required",
    )
    sanitize_parser.add_argument(
        "--output",
        help="new local sanitized workbook path; defaults beside the input workbook",
    )

    policy_parser = subcommands.add_parser("policy", help="create a local sanitization-policy template")
    policy_commands = policy_parser.add_subparsers(dest="policy_command", required=True)
    init_parser = policy_commands.add_parser("init", help="write an unapproved conservative policy template")
    init_parser.add_argument(
        "--evidence", action="store_true", help="preserve surrounding text for supported identifiers and block on uncertain findings"
    )
    init_parser.add_argument(
        "--output",
        default="sanitization-policy.json",
        help="new local JSON policy path; defaults to ./sanitization-policy.json",
    )
    return parser


def _default_scan_output(input_path: str) -> str:
    """Place value-free reports beside the source when no output is supplied."""
    source = Path(input_path)
    return str(source.with_name(f"{source.stem}-privacy-report.json"))


def _default_sanitized_output(input_path: str) -> str:
    """Build a distinct, same-extension output path without touching the source."""
    source = Path(input_path)
    return str(source.with_name(f"{source.stem}-sanitized{source.suffix}"))


def _policy_template(evidence: bool = False) -> dict[str, object]:
    """Return a conservative template that still requires human approval."""
    rules = [
        {"category": "personal_name", "action": "pseudonymize"},
        {"category": "email_address", "action": "pseudonymize"},
        {"category": "phone_number", "action": "mask"},
        {"category": "nik", "action": "generalize"},
        {"category": "npwp", "action": "generalize"},
        {"category": "employee_identifier", "action": "pseudonymize"},
        {"category": "organizational_identifier", "action": "pseudonymize"},
        {"category": "internal_url", "action": "remove"},
        {"category": "network_path", "action": "remove"},
        {"category": "credential_or_secret", "action": "remove"},
        {"category": "internal_system_reference", "action": "remove"},
        {"category": "confidential_business_reference", "action": "remove"},
    ]
    if evidence:
        from privacy_scanner.detector import MATCH_PATTERNS

        for rule in rules:
            if rule["category"] in MATCH_PATTERNS:
                rule["scope"] = "match"
    return {
        "version": 1,
        "approved": False,
        "persistent_mapping": False,
        "uncertain_action": "block" if evidence else "remove",
        "unmatched_action": "block",
        "formula_action": "remove",
        "hyperlink_action": "remove_all",
        "comment_action": "remove_all",
        "metadata_action": "remove_all",
        "defined_name_action": "remove_all",
        "rules": rules,
        "exclusions": [],
    }


def _write_policy_template(output_path: str, evidence: bool = False) -> None:
    """Create a new local template without overwriting an existing policy."""
    destination = Path(output_path)
    if destination.exists():
        raise FileExistsError("Refusing to overwrite an existing local policy.")
    destination.parent.mkdir(parents=True, exist_ok=True)
    destination.write_text(json.dumps(_policy_template(evidence), indent=2) + "\n", encoding="utf-8")


def _progress(message: str) -> None:
    """Print value-free progress messages for an explicitly local operation."""
    print(f"[progress] {message}")


def _scan(input_path: str, output_path: str) -> int:
    from privacy_scanner.detector import scan_workbook
    from privacy_scanner.reporter import write_reports

    print("Starting local privacy scan.")
    with warnings.catch_warnings(record=True) as library_warnings:
        warnings.simplefilter("always", UserWarning)
        result = scan_workbook(input_path, progress=_progress)
    if library_warnings:
        print("[warning] Some workbook features may require manual inspection.")
    print("Writing value-free local reports.")
    json_path, markdown_path = write_reports(result, output_path)
    print(
        "Scan complete. Local reports were written:\n"
        f"- JSON report: {json_path}\n"
        f"- Markdown report: {markdown_path}\n"
        f"- Findings: {len(result.findings)}\n"
        f"- Manual-review items: {result.manual_review_count}\n"
        "Sharing status: UNDETERMINED — a scan cannot determine that a workbook is safe to share."
    )
    return 0


def _sanitize(
    input_path: str,
    policy_path: str | None,
    output_path: str,
    use_conservative_policy: bool = False,
) -> int:
    from privacy_scanner.sanitizer import SanitizationBlocked, conservative_policy, load_policy, sanitize_workbook, write_audit_report

    policy = conservative_policy() if use_conservative_policy else load_policy(policy_path or "")
    print("Starting local sanitization. The source workbook will not be modified.")
    with warnings.catch_warnings(record=True) as library_warnings:
        warnings.simplefilter("always", UserWarning)
        try:
            result = sanitize_workbook(input_path, output_path, policy, progress=_progress)
        except SanitizationBlocked as exc:
            print(f"Sanitization blocked. {exc} Use the local scan report to identify items for review.", file=sys.stderr)
            return 2
    if library_warnings:
        result = replace(
            result,
            warnings=tuple(
                dict.fromkeys(
                    (*result.warnings, "One or more unsupported workbook features may not have been preserved; manually inspect the sanitized copy.")
                )
            ),
        )
        print("[warning] Unsupported workbook features may not have been preserved. Review the audit and sanitized copy.")
    print("Writing value-free local sanitization audit reports.")
    audit_json_path, audit_markdown_path = write_audit_report(result, output_path)
    file_summary = (
        f"- Sanitized workbook: {output_path}\n"
        f"- JSON audit: {audit_json_path}\n"
        f"- Markdown audit: {audit_markdown_path}"
    )
    if result.validation_passed:
        print(
            "Sanitization complete. Local files were written:\n"
            f"{file_summary}\n"
            "Validation status: NO UNRESOLVED RULE-BASED RISKS DETECTED.\n"
            "Sharing status: UNDETERMINED — Manual review is still required; this tool cannot declare the workbook safe to share."
        )
        return 0
    print(
        "Sanitization completed with unresolved privacy risks. Review the local audit before any sharing:\n"
        f"{file_summary}\n"
        "Validation status: UNRESOLVED PRIVACY RISKS DETECTED.\n"
        "Sharing status: UNSAFE FOR EXTERNAL SHARING PENDING MANUAL REVIEW.",
        file=sys.stderr,
    )
    return 1


def main(argv: Sequence[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        # Import only when a command runs so ``--help`` works before dependencies
        # are installed. All imports and processing remain local.
        if args.command == "scan":
            return _scan(args.input, args.output or _default_scan_output(args.input))
        if args.command == "sanitize":
            return _sanitize(
                args.input,
                args.policy,
                args.output or _default_sanitized_output(args.input),
                args.use_conservative_policy,
            )
        if args.command == "policy" and args.policy_command == "init":
            _write_policy_template(args.output, args.evidence)
            print("Policy template created locally. Review it and set approved to true before sanitization.")
            return 0
    except Exception:
        # Library exceptions may embed workbook content; never surface them.
        print("Operation failed safely. No workbook content was displayed.", file=sys.stderr)
        return 2
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
