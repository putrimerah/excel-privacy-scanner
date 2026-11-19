#!/usr/bin/env python3
"""Local-only command-line interface for Excel privacy scanning and sanitization."""

from __future__ import annotations

import argparse
from collections.abc import Sequence
import sys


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
        required=True,
        help="local report directory, .json path, or .md path; both JSON and Markdown are written",
    )

    sanitize_parser = subcommands.add_parser(
        "sanitize",
        help="create a separate sanitized copy using an explicitly approved local policy",
    )
    sanitize_parser.add_argument("--input", required=True, help="local source workbook; it is never modified")
    sanitize_parser.add_argument("--policy", required=True, help="local approved JSON sanitization policy")
    sanitize_parser.add_argument("--output", required=True, help="new local sanitized workbook path")
    return parser


def _scan(input_path: str, output_path: str) -> int:
    from privacy_scanner.detector import scan_workbook
    from privacy_scanner.reporter import write_reports

    write_reports(scan_workbook(input_path), output_path)
    print("Scan complete. JSON and Markdown reports were written locally.")
    return 0


def _sanitize(input_path: str, policy_path: str, output_path: str) -> int:
    from privacy_scanner.sanitizer import load_policy, sanitize_workbook, write_audit_report

    policy = load_policy(policy_path)
    result = sanitize_workbook(input_path, output_path, policy)
    write_audit_report(result, output_path)
    if result.validation_passed:
        print("Sanitization complete. A local audit report was written. Manual review is still required.")
        return 0
    print("Sanitization completed with unresolved privacy risks. Review the local audit report before any sharing.", file=sys.stderr)
    return 1


def main(argv: Sequence[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        # Import only when a command runs so ``--help`` works before dependencies
        # are installed. All imports and processing remain local.
        if args.command == "scan":
            return _scan(args.input, args.output)
        if args.command == "sanitize":
            return _sanitize(args.input, args.policy, args.output)
    except Exception:
        # Library exceptions may embed workbook content; never surface them.
        print("Operation failed safely. No workbook content was displayed.", file=sys.stderr)
        return 2
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
