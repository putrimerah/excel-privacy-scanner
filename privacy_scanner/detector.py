"""Local, rule-based inspection of Excel workbook structures and content.

This module deliberately stores only structural finding metadata. It never puts a
cell value, formula, comment, URL, or workbook property value into a finding.
"""

from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
import re
from typing import Callable, Iterable, Pattern

from openpyxl import load_workbook


SUPPORTED_EXTENSIONS = {".xlsx", ".xlsm", ".xltx", ".xltm"}
SEVERITY_ORDER = {"low": 0, "medium": 1, "high": 2, "critical": 3}
CONFIDENCE_ORDER = {"low": 0, "medium": 1, "high": 2}
ProgressCallback = Callable[[str], None]


@dataclass(frozen=True)
class Rule:
    """An opt-in extension rule evaluated locally against text-bearing objects."""

    category: str
    pattern: str
    severity: str = "medium"
    confidence: str = "medium"
    recommended_action: str = "Review and redact or remove if confidential."
    manual_review: bool = True


@dataclass(frozen=True)
class ScanConfig:
    """Configuration for deterministic, offline scans."""

    header_rows: int = 1
    custom_rules: tuple[Rule, ...] = ()


@dataclass(frozen=True)
class Finding:
    """A privacy finding without the matched value or other raw content."""

    category: str
    severity: str
    confidence: str
    location: str
    source: str
    recommended_action: str
    sheet_id: str | None = None
    manual_review: bool = False
    context_only: bool = False

    def to_dict(self) -> dict[str, object]:
        return {
            "category": self.category,
            "severity": self.severity,
            "confidence": self.confidence,
            "sheet_id": self.sheet_id,
            "location": self.location,
            "source": self.source,
            "recommended_action": self.recommended_action,
            "manual_review": self.manual_review,
            "context_only": self.context_only,
        }


@dataclass(frozen=True)
class WorksheetSummary:
    """Safe worksheet-level scan metadata; worksheet titles are intentionally omitted."""

    sheet_id: str
    visibility: str
    rows: int
    columns: int
    categories: tuple[str, ...]
    finding_count: int

    def to_dict(self) -> dict[str, object]:
        return {
            "sheet_id": self.sheet_id,
            "visibility": self.visibility,
            "rows": self.rows,
            "columns": self.columns,
            "categories": list(self.categories),
            "finding_count": self.finding_count,
        }


@dataclass(frozen=True)
class ScanResult:
    """Safe scan result suitable for JSON and Markdown reporting."""

    scanned_at: str
    workbook_type: str
    worksheet_count: int
    worksheets: tuple[WorksheetSummary, ...]
    findings: tuple[Finding, ...]
    category_counts: dict[str, int]
    manual_review_count: int
    limitations: tuple[str, ...]

    def to_dict(self) -> dict[str, object]:
        return {
            "report_version": 1,
            "scanned_at": self.scanned_at,
            "workbook_type": self.workbook_type,
            "worksheet_count": self.worksheet_count,
            "worksheets": [worksheet.to_dict() for worksheet in self.worksheets],
            "category_counts": dict(sorted(self.category_counts.items())),
            "manual_review_count": self.manual_review_count,
            "findings": [finding.to_dict() for finding in self.findings],
            "limitations": list(self.limitations),
        }


# Regexes deliberately favor conservative matches. They run only in process and
# matches are converted immediately to metadata-only findings.
EMAIL_RE = re.compile(r"(?<![\w.+-])[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}(?![\w-]|\.[\w.-])", re.I)
NIK_RE = re.compile(r"(?<!\d)(?:\d[ -]?){15}\d(?!\d)")
NPWP_FORMATTED_RE = re.compile(r"(?<!\d)\d{2}\.\d{3}\.\d{3}\.\d-\d{3}\.\d{3}(?!\d)")
NPWP_PLAIN_RE = re.compile(r"(?<!\d)\d{15}(?!\d)")
PHONE_RE = re.compile(
    r"(?<!\d)(?:\+62|62|0)[\s().-]*(?:\d[\s().-]*){7,13}\d(?!\d)"
)
MATCH_PATTERNS = {
    "nik": (NIK_RE,),
    "npwp": (NPWP_FORMATTED_RE, NPWP_PLAIN_RE),
    "email_address": (EMAIL_RE,),
    "phone_number": (PHONE_RE,),
}
SHAREPOINT_URL_RE = re.compile(r"(?:https?://|www\.)[^\s<>\"']*sharepoint[^\s<>\"']*", re.I)
INTERNAL_URL_RE = re.compile(
    r"https?://(?:[a-z0-9-]+\.)*(?:local|internal|intranet|corp|lan)(?:[:/][^\s<>\"']*)?",
    re.I,
)
NETWORK_PATH_RE = re.compile(r"(?:\\\\|(?<!:)//)[^\\/\s]+[\\/][^\s<>\"']+|file://[^\s<>\"']+", re.I)
CREDENTIAL_RE = re.compile(
    r"\b(?:password|passwd|pwd|api[ _-]?key|secret|access[ _-]?token|auth(?:entication)?[ _-]?token)\b\s*(?:=|:|is\b)",
    re.I,
)
BEARER_RE = re.compile(r"\bbearer\s+[A-Za-z0-9._~+/-]{8,}\b", re.I)
UNCERTAIN_TEXT_RE = re.compile(
    r"\b(?:confidential|restricted|internal\s+(?:only|use)|personal\s+data|customer\s+data|employee\s+data|payroll|bank\s+account|rekening)\b",
    re.I,
)
SYSTEM_REFERENCE_RE = re.compile(r"\b(?:sap|workday|salesforce|oracle|servicenow|jira)\b", re.I)
BUSINESS_REFERENCE_RE = re.compile(
    r"\b(?:project|client|customer|account|contract|deal|invoice)\s*(?:#|:|-)?\s*[A-Z0-9][A-Z0-9_-]{2,}\b",
    re.I,
)

HEADER_CONTEXTS: tuple[tuple[re.Pattern[str], str, str, str], ...] = (
    (re.compile(r"\b(?:full[ _-]?name|name|nama)\b", re.I), "personal_name", "medium", "medium"),
    (re.compile(r"\b(?:e-?mail|email)\b", re.I), "email_address", "medium", "high"),
    (re.compile(r"\b(?:phone|mobile|tel(?:ephone)?|no\.?\s*hp)\b", re.I), "phone_number", "medium", "medium"),
    (re.compile(r"\bnik\b|national[ _-]?id|identity[ _-]?number", re.I), "nik", "high", "medium"),
    (re.compile(r"\bnpwp\b|tax[ _-]?id", re.I), "npwp", "high", "medium"),
    (re.compile(r"\b(?:employee|staff|personnel)[ _-]?(?:id|number|no)\b|\bnip\b", re.I), "employee_identifier", "medium", "medium"),
    (re.compile(r"\b(?:customer|client|account|vendor|organisation|organization)[ _-]?(?:id|number|code)\b", re.I), "organizational_identifier", "medium", "medium"),
    (re.compile(r"\b(?:password|passwd|pwd|secret|token|api[ _-]?key)\b", re.I), "credential_or_secret", "critical", "high"),
    (re.compile(r"\b(?:system|application|platform)[ _-]?(?:name|id|code)\b", re.I), "internal_system_reference", "low", "low"),
)

LIMITATIONS = (
    "Pattern and context heuristics can produce false positives and false negatives.",
    "Names, free text, organization-specific identifiers, images, charts, embedded objects, and encrypted content cannot be classified reliably in all cases.",
    "Formula results are not recalculated; formulas are inspected as stored expressions.",
    "A finding does not prove that content is confidential, and no sanitized file is automatically safe to share.",
    "Items marked for manual review require human assessment before disclosure or sanitization.",
)


def scan_workbook(
    path: str | Path,
    config: ScanConfig | None = None,
    progress: ProgressCallback | None = None,
) -> ScanResult:
    """Inspect a supported workbook locally without modifying it.

    The returned result intentionally excludes the input path, worksheet titles,
    and all values encountered during scanning.
    """
    workbook_path = Path(path)
    if workbook_path.suffix.lower() not in SUPPORTED_EXTENSIONS:
        raise ValueError("Unsupported workbook type. Use an OOXML Excel workbook.")
    if not workbook_path.is_file():
        raise ValueError("Input workbook was not found.")

    active_config = config or ScanConfig()
    if active_config.header_rows < 0:
        raise ValueError("header_rows must not be negative.")

    _notify(progress, "Opening workbook locally.")
    workbook = load_workbook(
        filename=workbook_path,
        read_only=False,
        data_only=False,
        keep_vba=workbook_path.suffix.lower() in {".xlsm", ".xltm"},
    )
    try:
        return _scan_loaded_workbook(workbook, workbook_path.suffix.lower(), active_config, progress)
    finally:
        workbook.close()


def _scan_loaded_workbook(
    workbook: object,
    workbook_type: str,
    config: ScanConfig,
    progress: ProgressCallback | None = None,
    *,
    generated_values: dict[tuple[str, str], str] | None = None,
) -> ScanResult:
    findings: dict[tuple[str, str | None, str, str], Finding] = {}
    compiled_custom_rules = [
        (rule, re.compile(rule.pattern, re.IGNORECASE)) for rule in config.custom_rules
    ]

    def add_finding(finding: Finding) -> None:
        """Deduplicate equivalent locations, retaining the stronger assessment."""
        key = (finding.category, finding.sheet_id, finding.location, finding.source)
        previous = findings.get(key)
        if previous is None:
            findings[key] = finding
            return
        if (
            SEVERITY_ORDER[finding.severity],
            CONFIDENCE_ORDER[finding.confidence],
            finding.manual_review,
        ) > (
            SEVERITY_ORDER[previous.severity],
            CONFIDENCE_ORDER[previous.confidence],
            previous.manual_review,
        ):
            findings[key] = finding

    worksheet_total = len(workbook.worksheets)
    for sheet_number, worksheet in enumerate(workbook.worksheets, start=1):
        sheet_id = f"worksheet-{sheet_number:03d}"
        _notify(progress, f"Scanning {sheet_id} ({sheet_number}/{worksheet_total}).")
        contexts = _scan_headers(worksheet, sheet_id, config.header_rows, add_finding)

        for row in worksheet.iter_rows():
            for cell in row:
                if cell.value is not None:
                    source = "formula" if cell.data_type == "f" else "cell_value"
                    is_header = cell.row <= config.header_rows
                    generated = generated_values is not None and cell.value == generated_values.get(
                        (sheet_id, cell.coordinate)
                    )
                    _scan_text(
                        text=_as_text(cell.value),
                        sheet_id=sheet_id,
                        location=cell.coordinate,
                        source=source,
                        contexts=() if is_header or generated else contexts.get(cell.column, ()),
                        custom_rules=compiled_custom_rules,
                        add_finding=add_finding,
                        patterns_only=is_header and source != "formula",
                    )
                if cell.comment and cell.comment.text:
                    _scan_text(
                        text=cell.comment.text,
                        sheet_id=sheet_id,
                        location=cell.coordinate,
                        source="comment",
                        contexts=(),
                        custom_rules=compiled_custom_rules,
                        add_finding=add_finding,
                    )
                if cell.hyperlink:
                    target = cell.hyperlink.target or cell.hyperlink.location
                    if target:
                        _scan_text(
                            text=target,
                            sheet_id=sheet_id,
                            location=cell.coordinate,
                            source="hyperlink",
                            contexts=(),
                            custom_rules=compiled_custom_rules,
                            add_finding=add_finding,
                        )

    _notify(progress, "Scanning workbook metadata and defined names.")
    _scan_workbook_metadata(workbook, compiled_custom_rules, add_finding)
    ordered_findings = tuple(
        sorted(
            findings.values(),
            key=lambda item: (item.sheet_id or "", item.location, item.source, item.category),
        )
    )
    findings_by_sheet: defaultdict[str, list[Finding]] = defaultdict(list)
    for finding in ordered_findings:
        if finding.sheet_id:
            findings_by_sheet[finding.sheet_id].append(finding)

    summaries = tuple(
        WorksheetSummary(
            sheet_id=f"worksheet-{number:03d}",
            visibility=worksheet.sheet_state,
            rows=worksheet.max_row,
            columns=worksheet.max_column,
            categories=tuple(sorted({item.category for item in findings_by_sheet[f"worksheet-{number:03d}"]})),
            finding_count=len(findings_by_sheet[f"worksheet-{number:03d}"]),
        )
        for number, worksheet in enumerate(workbook.worksheets, start=1)
    )
    category_counts = Counter(finding.category for finding in ordered_findings)
    result = ScanResult(
        scanned_at=datetime.now(timezone.utc).isoformat(timespec="seconds"),
        workbook_type=workbook_type,
        worksheet_count=len(workbook.worksheets),
        worksheets=summaries,
        findings=ordered_findings,
        category_counts=dict(category_counts),
        manual_review_count=sum(finding.manual_review for finding in ordered_findings),
        limitations=LIMITATIONS,
    )
    _notify(progress, "Local scan completed.")
    return result


def _scan_headers(
    worksheet: object,
    sheet_id: str,
    header_rows: int,
    add_finding: Callable[[Finding], None],
) -> dict[int, tuple[str, ...]]:
    """Identify sensitive column labels and build non-value context for columns."""
    contexts: defaultdict[int, set[str]] = defaultdict(set)
    for row_number in range(1, min(header_rows, worksheet.max_row) + 1):
        for cell in worksheet[row_number]:
            if cell.value is None:
                continue
            header = _as_text(cell.value)
            for pattern, category, severity, confidence in HEADER_CONTEXTS:
                if pattern.search(header):
                    contexts[cell.column].add(category)
                    add_finding(
                        Finding(
                            category=category,
                            severity=severity,
                            confidence=confidence,
                            sheet_id=sheet_id,
                            location=cell.coordinate,
                            source="column_header",
                            recommended_action="Review this labeled field and redact or remove sensitive values.",
                            manual_review=confidence == "low",
                        )
                    )
    return {column: tuple(sorted(categories)) for column, categories in contexts.items()}


def _scan_text(
    *,
    text: str,
    sheet_id: str | None,
    location: str,
    source: str,
    contexts: Iterable[str],
    custom_rules: Iterable[tuple[Rule, Pattern[str]]],
    add_finding: Callable[[Finding], None],
    patterns_only: bool = False,
) -> None:
    """Convert local matches to value-free findings."""
    if not text:
        return

    def add(
        category: str,
        severity: str,
        confidence: str,
        action: str,
        manual_review: bool = False,
        *,
        context_only: bool = False,
    ) -> None:
        add_finding(
            Finding(
                category=category,
                severity=severity,
                confidence=confidence,
                sheet_id=sheet_id,
                location=location,
                source=source,
                recommended_action=action,
                manual_review=manual_review,
                context_only=context_only,
            )
        )

    # Specific numeric identifiers are evaluated before telephone numbers.
    if match_spans(text, "nik"):
        add("nik", "high", "high", "Redact, tokenize, or remove the national identifier.")
    if match_spans(text, "npwp"):
        add("npwp", "high", "high", "Redact, tokenize, or remove the tax identifier.")
    if match_spans(text, "email_address"):
        add("email_address", "medium", "high", "Redact, pseudonymize, or remove the email address.")
    if match_spans(text, "phone_number"):
        add("phone_number", "medium", "high", "Redact, pseudonymize, or remove the phone number.")
    if SHAREPOINT_URL_RE.search(text) or INTERNAL_URL_RE.search(text):
        add("internal_url", "medium", "high", "Remove or replace the internal URL.")
    if NETWORK_PATH_RE.search(text):
        add("network_path", "medium", "high", "Remove or replace the network path.")
    if CREDENTIAL_RE.search(text) or BEARER_RE.search(text):
        add("credential_or_secret", "critical", "high", "Remove and rotate the credential or secret immediately.")
    if not patterns_only and SYSTEM_REFERENCE_RE.search(text):
        add("internal_system_reference", "low", "low", "Review whether the system reference is confidential.", True)
    if not patterns_only and (BUSINESS_REFERENCE_RE.search(text) or UNCERTAIN_TEXT_RE.search(text)):
        add("confidential_business_reference", "low", "low", "Manually review and redact if the reference is confidential.", True)

    for category in contexts:
        if category == "personal_name" and _looks_like_name(text):
            add("personal_name", "medium", "medium", "Pseudonymize or remove the personal name.", context_only=True)
        elif category in {"nik", "npwp"}:
            add(category, "high", "medium", "Verify and redact or remove this identifier.", True, context_only=True)
        elif category in {"employee_identifier", "organizational_identifier"}:
            add(category, "medium", "medium", "Pseudonymize or remove the identifier.", context_only=True)
        elif category == "credential_or_secret":
            add(category, "critical", "high", "Remove and rotate the credential or secret immediately.", context_only=True)
        elif category == "internal_system_reference":
            add(category, "low", "low", "Review whether the system reference is confidential.", True, context_only=True)

    for rule, pattern in custom_rules:
        if pattern.search(text):
            add(
                rule.category,
                rule.severity,
                rule.confidence,
                rule.recommended_action,
                rule.manual_review,
            )


def _scan_workbook_metadata(
    workbook: object,
    custom_rules: Iterable[tuple[Rule, Pattern[str]]],
    add_finding: Callable[[Finding], None],
) -> None:
    properties = workbook.properties
    for field_name in (
        "title",
        "subject",
        "creator",
        "keywords",
        "description",
        "category",
        "lastModifiedBy",
    ):
        value = getattr(properties, field_name, None)
        if value:
            _scan_text(
                text=_as_text(value),
                sheet_id=None,
                location=f"metadata:{field_name}",
                source="workbook_metadata",
                contexts=(),
                custom_rules=custom_rules,
                add_finding=add_finding,
            )

    for position, defined_name in enumerate(workbook.defined_names.values(), start=1):
        text = " ".join(
            value for value in (_as_text(defined_name.name), _as_text(defined_name.attr_text)) if value
        )
        _scan_text(
            text=text,
            sheet_id=None,
            location=f"defined-name-{position:03d}",
            source="defined_name",
            contexts=(),
            custom_rules=custom_rules,
            add_finding=add_finding,
        )

    for position, property_ in enumerate(getattr(workbook, "custom_doc_props", ()), start=1):
        text = " ".join(
            value
            for value in (_as_text(getattr(property_, "name", None)), _as_text(getattr(property_, "value", None)))
            if value
        )
        _scan_text(
            text=text,
            sheet_id=None,
            location=f"custom-property-{position:03d}",
            source="workbook_metadata",
            contexts=(),
            custom_rules=custom_rules,
            add_finding=add_finding,
        )


def match_spans(text: str, category: str) -> tuple[tuple[int, int], ...]:
    """Locate precise matches in memory for rules that can preserve surrounding text."""
    return tuple(
        match.span()
        for pattern in MATCH_PATTERNS.get(category, ())
        for match in pattern.finditer(text)
        if category != "phone_number" or 8 <= len(re.sub(r"\D", "", match.group())) <= 15
    )


def _looks_like_name(text: str) -> bool:
    candidate = text.strip()
    return bool(re.fullmatch(r"[A-Za-zÀ-ÖØ-öø-ÿ][A-Za-zÀ-ÖØ-öø-ÿ .'-]{1,79}", candidate))


def _notify(progress: ProgressCallback | None, message: str) -> None:
    """Emit safe progress text only; callers never receive workbook content."""
    if progress:
        progress(message)


def _as_text(value: object) -> str:
    """Normalize only in memory; normalized text is never emitted by this package."""
    if value is None:
        return ""
    return value if isinstance(value, str) else str(value)
