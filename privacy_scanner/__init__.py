"""Local-first, value-free Excel privacy inspection and sanitization tools."""

from .detector import Finding, Rule, ScanConfig, ScanResult, WorksheetSummary, scan_workbook
from .reporter import write_reports
from .sanitizer import (
    SanitizationBlocked,
    SanitizationError,
    SanitizationPolicy,
    SanitizationResult,
    conservative_policy,
    load_policy,
    sanitize_workbook,
    write_audit_report,
)

__all__ = [
    "Finding",
    "Rule",
    "ScanConfig",
    "ScanResult",
    "WorksheetSummary",
    "SanitizationBlocked",
    "SanitizationError",
    "SanitizationPolicy",
    "SanitizationResult",
    "conservative_policy",
    "load_policy",
    "sanitize_workbook",
    "scan_workbook",
    "write_audit_report",
    "write_reports",
]

__version__ = "0.3.0"
